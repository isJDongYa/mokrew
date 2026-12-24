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
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import { batch, blank, formula, open, range, read, roundMatrices, sha, sheet } from '../xlsx-function-roundtrip.mjs';

const checkFiles = documentCheck('xlsx', 'value-members');
// Object member syntax and values, tested separately from standalone functions.

const settings={preview:false},file='members.xlsx',report={},output=checkFiles.output + '/report.json';
const bad='#VALUE!',missing='#FIELD!';
const install=(s,cases)=>batch(s,...cases.map(([r,expr])=>formula(r,expr)));
const run=(s,cases,matrices,extra)=>roundMatrices(s,file,settings,cases,matrices,extra);
function scenario(name,fn){
  test(name,()=>{const s=blank(file,settings);try{fn(s)}finally{s.close()}});
}

scenario('nine methods on immutable entities, order, dynamic field and metadata dependencies',s=>{
  const states=[['Team','Design','Ada','Score',12.5,328,'0.00'],['Name','Research','Eve','Ratio',0.5,550,'0%']];
  const build=([key,team,name,score,num,icon,fmt])=>{
    batch(s,range('A1',[['Name',name],['Team',team],['Location','Paris'],[score,num],[key,icon],[fmt,'Paris']]));
    const fields=[['Location','Paris'],['Name',name],[score,num],['Team',team]];
    const select=key==='Team'?team:name;
    const cases=[
      ['D1','_xlfn.ENTITY(B1,A1:A4,B1:B4)',name],
      ['E1','D1.GetFieldNames()','Location'],['G1','D1.GetFields()','Location'],
      ['J1','D1.GetFieldValues()', 'Paris'],['L1','D1.GetFields(A5,A4)',key],
      ['O1','D1.GetFieldValues(A5,A4)',select],['P1','D1.HasField(A4)',true],
      ['P2','D1.HasField("Score")',score==='Score'],['P3','D1.RemoveFields(A5,"missing")',name],
      ['P4','P3.HasField("Name")',key!=='Name'],['P5','D1.SetEntityText(B2)',team],
      ['P6','P5.Name',name],['P7','D1.SetFields(A5,B4,"Long Name",B2)',name],
      ['P8','P7.[Long Name]',team],['P9','P7.GetFieldValues(A5)',num],
      ['P10','D1.SetIcon(B5)',name],['P11','P10.Team',team],
      ['P12','B4.SetNumberFormat(A6)',num],['P13','P12+1',num+1],
      ['P14','D1.Team',team],['P15','D1.GetFieldValues(A5)',select],
      ['P16','_xlfn.FIELDVALUE(P7,A5)',num],['P17','D1.GetFieldValues(A4).SetNumberFormat(A6)',num],
    ];
    return {cases,matrices:{E1:fields.map(([k])=>[k]),G1:fields,J1:fields.map(([,v])=>[v]),
      L1:[[key,select],[score,num]],O1:[[select],[num]]},inspect:t=>{
      assert.equal(read(t,'P10').iconIndex,icon);
      assert.equal(read(t,'D1').iconIndex,undefined);
      assert.equal(read(t,'P3').valueFields.count,3);
      assert.equal(read(t,'P7').valueFields.count,5);
      assert.equal(read(t,'D1').valueFields.count,4);
      for(const cell of ['P12','P17']){
        assert.equal(read(t,cell).preferredFormat,fmt);
        assert.equal(read(t,cell).formattedValue,fmt==='0.00'?'12.50':'50%');
      }
      assert.equal(read(t,'P13').preferredFormat,undefined);
    }};
  };
  report.dependencies=[...states,states[0]].map((state,i)=>{
    const {cases,matrices,inspect}=build(state);
    if(!i)install(s,cases);
    return {state,...run(s,cases,matrices,inspect)};
  });
});

scenario('arity, missing fields, blank vs error, nested values, duplicates and invalid inputs',s=>{
  const items=[
    ['_xlfn.ENTITY("Ada","Name","Ada","Age",42)','Ada'],
    ['D1.GetFields("missing")',missing],['D1.GetFieldValues("Age","absent")',missing],
    ['D1.GetFieldNames("Age")',bad],['D1.HasField()',bad],['D1.HasField("nAmE")',true],
    ['D1.HasField("absent")',false],['D1.RemoveFields()',bad],
    ['D1.RemoveFields(D1.GetFieldNames()).GetFields()',missing],
    ['D1.RemoveFields("Name","Age").HasField("Age")',false],
    ['D1.SetEntityText()',bad],['(3).SetEntityText("Ada")',bad],['D1.SetEntityText("")',''],
    ['D1.SetFields("missing")',bad],['D1.SetFields("",3)',bad],
    ['D1.SetFields({"a","b"},{1;2})',bad],['D1.SetFields("name",3,"Name",4).name',4],
    ['D1.SetFields("Profile",D1).Profile.Age',42],['(7).SetFields("x",6).x',6],
    ['D1.SetFields("Blank",A1).HasField("Blank")',true],['D1.SetFields("Blank",A1).Blank',0],
    ['D1.SetFields("Fault",1/0).Fault','#DIV/0!'],['D1.[Unknown field]',missing],
    ['"x".HasField("Name")',bad],['(4).GetFieldNames()',bad],['(TRUE).GetFieldValues("Age")',bad],
    ['D1.RemoveFields("not here").Age',42],['(7).RemoveFields("absent")',7],
    ['D1.SetIcon("invalid")',bad],['D1.SetIcon(1,2)',bad],['D1.SetIcon(0)','Ada'],
    ['D1.SetIcon(550.9)','Ada'],['D1.SetIcon(551)','Ada'],['D1.SetIcon(4).SetIcon()','Ada'],
    ['(123).SetNumberFormat("0.0").SetNumberFormat()',123],['"Ada".SetNumberFormat("0.00")','Ada'],
    ['(123).SetNumberFormat("0","0")',bad],['(1).SetNumberFormat("""bad")',bad],
    ['(1/0).SetNumberFormat("0")','#DIV/0!'],['D1.GetFieldValues("Age")',42],
    ['D1.SetFields("Age",23).GetFieldValues("Age")',23],['D1.Age',42],['ISBLANK(D1.SetFields("Blank",A1).Blank)',true],
    ['TYPE(D1.GetFieldValues("Age"))',64],['ROWS(D1.GetFieldValues("Age"))',1],
    ['TYPE(D1.Age)',1],['ROWS(D1.GetFieldNames())',2],
    ['(2).SetFields(D1.GetFieldNames(),D1.GetFieldValues()).Name','Ada'],
  ];
  const cases=items.map(([expr,value],i)=>['D'+(i+1),expr,value]);
  install(s,cases);
  report.boundaries=run(s,cases,{},t=>{
    assert.deepEqual(['D31','D32','D33','D34'].map(r=>read(t,r).iconIndex),[1,550,1,undefined]);
    assert.equal(read(t,'D35').preferredFormat,undefined);
  });
});

scenario('spilled objects retain fields, icon indices and number formats, relative references copy',s=>{
  const cases=[
    ['A1','_xlfn.ENTITY("Ada","Name","Ada")','Ada'],['A2','_xlfn.ENTITY("Eve","Name","Eve")','Eve'],
    ['C1','IF(A1.HasField("Name"),A1.Name,"none")','Ada'],['C2','IF(A2.HasField("Name"),A2.Name,"none")','Eve'],
    ['F1','(A1:A2).SetFields("Active",TRUE)','Ada'],['F4','_xlfn.ANCHORARRAY(F1).HasField("Active")',true],
    ['F7','_xlfn.ANCHORARRAY(F1).GetFieldValues("Name")','Ada'],
    ['F10','F2.Name','Eve'],['F11','F2.Active',true],['H1','(A1:A2).SetIcon({4;328})','Ada'],
    ['H4','(A1:A2).SetEntityText({"One";"Two"})','One'],['H7','H5.Name','Eve'],
    ['J1','A1.HasField({"Name","Other"})',true],['J4','(A1:A2).RemoveFields("Name")','Ada'],
    ['J7','J5.HasField("Name")',false],['J8','(A1:A2).GetFields()',bad],
    ['L1','{12.5;0.25}.SetNumberFormat({"0.00";"0%"})',12.5],
    ['L4','A1.SetFields("List",{4,8}).List',4],
  ];
  install(s,cases.filter(([r])=>r!=='C2'));
  s.apply({kind:'sheet.copyCell',sourceSheetId:sheet,destinationSheetId:sheet,sourceCell:'C1',destinationCell:'C2',paste:'formulas'});
  const pair=[['Ada'],['Eve']];
  report.arrays=run(s,cases,{F1:pair,F4:[[true],[true]],F7:pair,H1:pair,H4:[['One'],['Two']],
    J1:[[true,false]],J4:pair,L1:[[12.5],[0.25]],L4:[[4,8]]},t=>{
    assert.deepEqual(['H1','H2'].map(r=>read(t,r).iconIndex),[4,328]);
    assert.deepEqual(['L1','L2'].map(r=>read(t,r).formattedValue),['12.50','25%']);
  });
});

test('linked metadata: use visible keys only, disallow entity relabeling, leave source bytes intact',()=>{
  const fileName='xlsx-67-soundings-extension-register.xlsx';
  const raw=readFileSync(resolve(checkFiles.fixtures,fileName));
  const parts=unzipSync(raw);
  const entries=[['Height','d','17.25'],['Enabled','b','1'],['Empty','s',''],['Hidden','s','invisible'],['_private','s','internal']];
  const protectedParts=[];
  for(const [part,end,body] of [
    ['structures','</s></rvStructures>',entries.map(([name,type])=>'<k n="'+name+'" t="'+type+'"/>')],
    ['values','</rv></rvData>',entries.map(([,,v])=>'<v>'+v+'</v>')],
    ['flags','</keyFlags>',entries.map(([name])=>'<key name="'+name+'"><flag name="ShowInDotNotation" value="'+(name==='Hidden'?0:1)+'"/></key>')]
  ]){
    const key='xl/richData/source-'+part+'.xml',xml=strFromU8(parts[key]);
    protectedParts.push(key);
    assert.ok(xml.includes(end));
    parts[key]=strToU8(xml.replace(end,body.join('')+end));
  }
  const sample=zipSync(parts,{mtime:new Date(2026,11,16)});
  const s=open(file,sample,settings);
  try{
    const cases=[
      ['T1','D2.GetFieldNames()','Empty'],['V1','D2.GetFields()','Empty'],['Y1','D2.GetFieldValues("Empty","Height")',''],
      ['T5','D2.HasField("Hidden")',false],['T6','D2.HasField("_private")',false],['T7','D2.Height',17.25],
      ['T8','D2.Hidden',missing],['T9','D2.GetFieldValues("_private")',missing],['T10','D2.SetEntityText("rename")',bad],
      ['T11','D2.RemoveFields("Height").HasField("Height")',false],['T12','D2.SetFields("Height",7).Height',7],
      ['T13','D2.Height',17.25],['T14','D2.HasField("License")',false],
    ];
    install(s,cases);
    const expected=[['Empty',''],['Enabled',true],['Height',17.25]];
    const verified=run(s,cases,{T1:expected.map(([k])=>[k]),V1:expected,Y1:[[''],[17.25]]},t=>{
      assert.equal(t.ast().worksheets.get(sheet).cells.find(cell=>cell.reference==='D2').metadata.richValue.type,'_sourceattribution');
    });
    for(const mode of ['incremental','full']){
      const output=unzipSync(s.compile({mode}).bytes);
      for(const key of protectedParts)assert.deepEqual(output[key],parts[key],key+' '+mode);
    }
    report.linked={fileName,sha256:sha(raw),protectedParts,...verified};
  }finally{s.close()}
});

after(()=>{if(output&&Object.keys(report).length===4)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
