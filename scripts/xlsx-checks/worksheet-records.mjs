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
import { xlsxSchemaCheck } from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';
// ECMA-376 P1 §§18.2, 18.3, 18.18. Fixture mutations are in memory only.
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {spawnSync} from 'node:child_process';
import {resolve} from 'node:path';
import {fileURLToPath} from 'node:url';
import {strToU8 as data,strFromU8 as text,unzipSync,zipSync} from 'fflate';
import {open,read,set,sha,sheet as sheetId} from '../xlsx-function-roundtrip.mjs';

const runFiles=xlsxSchemaCheck('worksheet-records', { iso: true });
const {fixtures:fx,reportFile:output}=runFiles;
const ecma=runFiles.schema,iso=runFiles.iso;
const {validateOoxmlSchema}=await installed('document/dist/opc/ooxml/schemaValidation.js');
const {parseOoxmlXml}=await installed('document/dist/opc/ooxml/xmlAst.js');
const page='xl/worksheets/sheet1.xml',second='xl/worksheets/sheet2.xml',book='xl/workbook.xml';
const chart='xl/chartsheets/sheet1.xml',sheet2='workbook:sheet:2';
const single='xl/worksheet-soundings.xml',mapped='xl/tables/mapped-notes.xml';
const modes=['incremental','full'];
const stats={originals:{},profiles:{}},variants=[];
const files=['44-retention-workbook-structure','54-estuary-calibration-register','67-soundings-extension-register','81-harbor-xml-maps',
  '98-name-scopes-and-autosum','100-what-if-capacity-plan','101-harbor-linked-intake','90-strict-calendar-lexicals','90-transitional-calendar-lexicals','110-strict-element-catalog'];
const originals=Object.fromEntries(files.map(key=>{
  const name='xlsx-'+key+'.xlsx',source=readFileSync(resolve(fx,name));
  const id=key.split('-').slice(0,/^(90|110)-/u.test(key)?2:1).join('-');
  stats.originals[id]={name,sha256:sha(source)};
  return [id,unzipSync(source)];
}));
const main='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const rel='http://schemas.openxmlformats.org/officeDocument/2006/';
const draw='http://schemas.openxmlformats.org/drawingml/2006/';
function family(id,strict){
  const z=originals[id];
  if(!strict)return z;
  return Object.fromEntries(Object.entries(z).map(([p,bytes])=>[p,!/\.(?:xml|rels)$/u.test(p)||bytes[0]===255||bytes[0]===254?bytes:
    data(text(bytes).replaceAll(main,'http://purl.oclc.org/ooxml/spreadsheetml/main')
      .replaceAll(rel,'http://purl.oclc.org/ooxml/officeDocument/')
      .replaceAll(draw,'http://purl.oclc.org/ooxml/drawingml/'))]));
}
function edit(z,p,from,to){
  const xml=text(z[p]),next=xml.replace(from,to);
  assert.notEqual(next,xml,p+' '+String(from));
  return {...z,[p]:data(next)};
}
const doc=z=>open('records.xlsx',z instanceof Uint8Array?z:Buffer.from(zipSync(z,{level:1})),{preview:false});
const ws=(s,id=sheetId)=>s.ast().worksheets.get(id);
const command=(kind,args)=>({kind:'sheet.'+kind,sheetId,...args});
const batch=(s,...commands)=>s.apply({kind:'document.batch',commands});
const publish=(items,sheet=sheetId,patch=false)=>command('setWebPublishItems',{items,sheetId:sheet,...(patch?{patch}:{})});
const tags=cells=>command('setSmartTags',{cells});
const watch=(...refs)=>command('setCellWatches',{watches:refs.map(reference=>({reference}))});
const ignored=errors=>command('setIgnoredErrors',{errors});
const scenarios=(scenarios,sheet=sheetId)=>command('setScenarios',{scenarios,sheetId:sheet});
const link=(range,args)=>command('setHyperlink',{range,...args});
const define=(name,formula,options={})=>({kind:'workbook.upsertDefinedName',name,formula,...options});
const bits=['evalError','twoDigitTextYear','numberStoredAsText','formula','formulaRange','unlockedFormula',
  'emptyCellReference','listDataValidation','calculatedColumn'];
const sources=['sheet','printArea','autoFilter','range','chart','pivotTable','query','label'];
const records=sources.map((sourceType,i)=>({id:i+1,divId:'block'+i,destinationFile:'local.html',sourceType,
  ...(i===3?{sourceReference:'C10:D12'}:{}),...(i>=4?{sourceObject:'Object '+i}:{}),
  ...(i===7?{title:'测量',autoRepublish:true}:{})}));
const tagList=[{typeIndex:0,xmlBased:true,properties:[{key:'Gauge',value:'007'},{key:'站点',value:'上海'}]},
  {typeIndex:1,deleted:true}];
const cats=[{reference:'A10',tags:tagList},{reference:'A11',tags:[{typeIndex:0}]}];
const scenario={current:0,show:1,summaryRanges:['C12','D14:E15'],items:[
  {name:'Peak',hidden:true,locked:true,user:'Analyst',comment:'High tide',inputs:[
    {reference:'C11',value:'27.2',numberFormatId:2},{reference:'D12',value:'19',deleted:true},
    {reference:'F13',value:'12',undone:true}]},
  {name:'Low',inputs:[{reference:'C11',value:'22.4'}]}]};
const allFlags=Object.fromEntries(bits.map(n=>[n,true]));
const init=[{kind:'workbook.setSmartTagRegistry',registry:{types:[{namespaceUri:'urn:station',name:'Gauge'},{name:'Marker'}]}},
  tags(cats),watch('A10','B12'),ignored([{ranges:['A10:A12','B14'],...allFlags},{ranges:['C12']}]),
  scenarios(scenario),publish(records)];
function native(profile,path,xml,valid=true){
  const check=validateOoxmlSchema(new Map([[path,data(xml)]]),[{path,contentType:'application/xml'}],profile);
  assert.equal(check.checkedParts,1,path);
  assert.equal(check.invalidParts,valid?0:1,path+' '+JSON.stringify(check.issues));
}
function normalized(bytes,path){
  const name=n=>[n.name.namespaceUri,n.name.localName];
  const walk=n=>n.kind==='element'?[name(n),n.attributes.map(a=>[name(a),a.value]).sort(),n.children.map(walk)]:n.value;
  return walk(parseOoxmlXml(text(bytes),path).children.find(n=>n.kind==='element'));
}
for(const profile of ['strict','transitional']){
  const strict=profile==='strict',sample=n=>family(n,strict);
  const record=stats.profiles[profile]={rounds:[],diagnostics:[]},parts=[];
  variants.push({profile,record,parts});
  const capture=(z,p,label='source')=>{
    const xml=text(z[p]);
    native(profile,p,xml);
    parts.push([label,p,xml]);
  };
  function round(label,z,paths,verify,change,inspect=()=>{}){
    const s=doc(z);
    try{
      assert.equal(s.ast().workbook.conformance,profile);
      for(const p of paths)capture(z,p);
      for(const phase of ['source','edited']){
        if(phase==='edited'){
          const snapshot=s.ast();
          change(s);
          assert.ok(s.undo());
          assert.equal(s.ast(),snapshot);
          assert.ok(s.redo());
        }
        verify(s,phase);
        for(const mode of modes){
          const bytes=s.compile({mode}).bytes,archive=unzipSync(bytes),reopened=doc(bytes);
          const hashes={};
          try{
            verify(reopened,phase);
            for(const p of paths){
              capture(archive,p,phase);
              hashes[p]=sha(archive[p]);
              if(phase==='source')assert.deepEqual(normalized(archive[p],p),normalized(z[p],p));
            }
            inspect(archive,phase);
            record.rounds.push({label,phase,mode,hashes});
          }finally{reopened.close()}
        }
      }
    }finally{s.close()}
  }
  function reject(z,p,from,to,reason){
    const bad=edit(z,p,from,to);
    let seen;
    try{
      const s=doc(bad);
      try{seen=s.ast().parseDiagnostics.map(d=>d.message).find(m=>reason.test(m))}finally{s.close()}
    }catch(e){seen=e.message}
    assert.match(seen??'',reason,p+' '+from+' '+seen);
    record.diagnostics.push({p,from:String(from),to,seen});
  }
  function refuse(s,cmd,reason){
    const snapshot=s.ast();
    assert.throws(()=>s.apply(cmd),reason);
    assert.equal(s.ast(),snapshot);
    record.diagnostics.push({command:cmd.kind,reason:String(reason)});
  }
  function staged(input,commands){
    const s=doc(input);
    try{
      batch(s,...commands);
      return unzipSync(s.compile({mode:'incremental'}).bytes);
    }finally{s.close()}
  }
  const seeded=()=>staged(sample(98),init);
  test(profile+' / worksheet smart tags, watched cells, ignored errors, scenarios and all publication records',()=>{
    const seed=seeded();
    const x='<x:extLst><x:ext><p:note xmlns:p="urn:check:local">sample</p:note></x:ext></x:extLst>';
    const withExtension=edit(seed,page,'</x:ignoredErrors>',x+'</x:ignoredErrors>');
    round('worksheet',withExtension,[book,page],(s,phase)=>{
      const w=ws(s),changed=phase==='edited';
      assert.deepEqual(w.cellWatches.map(v=>v.reference),changed?['B12']:['A10','B12']);
      assert.equal(w.smartTags[0].tags[0].typeId,s.ast().workbook.smartTagTypes[0].id);
      assert.equal(w.smartTags[0].tags[0].properties[0].value,changed?'008':'007');
      assert.equal(w.smartTags[0].tags[0].xmlBased,true);
      assert.equal(w.smartTags[0].tags[1].deleted,true);
      assert.equal(w.smartTags[1].tags[0].deleted,false);
      assert.equal(w.smartTags[1].tags[0].xmlBased,false);
      const err=w.ignoredErrors;
      for(const bit of bits)assert.equal(err[0][bit],!changed||bit==='formula');
      if(!changed)for(const bit of bits)assert.equal(err[1][bit],false);
      assert.deepEqual(err[0].ranges,['A10:A12','B14']);
      assert.deepEqual(w.webPublishItems.map(item=>item.sourceType),sources);
      assert.ok(w.webPublishItems.every(item=>item.publication==='metadata-only-never-write'));
      assert.equal(w.webPublishItems[3].sourceReference,changed?'D10:E11':'C10:D12');
      assert.equal(w.webPublishItems[7].autoRepublish,true);
      assert.equal(w.webPublishItems[0].autoRepublish,false);
      assert.equal(w.scenarios.current,changed?1:0);
      assert.deepEqual(w.scenarios.summaryRanges,scenario.summaryRanges);
      const [first,other]=w.scenarios.items;
      assert.deepEqual([first.user,first.comment,first.locked,first.hidden],['Analyst','High tide',true,true]);
      assert.deepEqual([other.locked,other.hidden],[false,false]);
      assert.deepEqual(first.inputs.map(a=>[a.reference,a.value,a.numberFormatId,a.deleted,a.undone]),
        [['C11',changed?'42':'27.2',2,false,false],['D12','19',undefined,true,false],['F13','12',undefined,false,true]]);
    },s=>{
      const next=structuredClone(cats),v=structuredClone(scenario);
      next[0].tags[0].properties[0].value='008';
      v.current=1;
      v.items[0].inputs[0].value='42';
      batch(s,watch('B12'),tags(next),ignored([{ranges:['A10:A12','B14'],formula:true}]),scenarios(v),
        publish([{id:4,sourceReference:'D10:E11'}],sheetId,true));
    },archive=>assert.match(text(archive[page]),/urn:check:local/u));
  });
  test(profile+' / row insertion shifts live references but freezes deleted and undone scenario inputs',()=>{
    const z=seeded();
    round('axis',z,[page],(s,phase)=>{
      const w=ws(s),changed=phase==='edited';
      assert.deepEqual(w.scenarios.items[0].inputs.map(c=>c.reference),[changed?'C12':'C11','D12','F13']);
      assert.deepEqual(w.scenarios.summaryRanges,changed?['C13','D15:E16']:scenario.summaryRanges);
      assert.equal(w.cellWatches[0].reference,changed?'A11':'A10');
      assert.equal(w.smartTags[0].reference,changed?'A11':'A10');
      assert.equal(w.webPublishItems[3].sourceReference,changed?'C11:D13':'C10:D12');
      assert.deepEqual(w.ignoredErrors[0].ranges,changed?['A11:A13','B15']:['A10:A12','B14']);
    },s=>s.apply(command('insertRows',{beforeRow:10,count:1})));
  });

  test(profile+' / original 54 hyperlink, internal targets, external relationships and removal',()=>{
    const z=sample(54);
    const site='https://notebook.example/estuary%20calibration';
    round('hyperlinks',z,[page],(s,phase)=>{
      const h=ws(s).hyperlinks;
      assert.equal(h[0].reference,'A2');
      if(phase==='source'){
        assert.equal(h[0].target,site);
        assert.equal(h[0].relationshipId,'rSurveyNotebook');
      }else{
        assert.equal(h[0].kind,'internal');
        assert.equal(h[0].location,'B2');
        assert.equal(h[0].relationshipId,undefined);
        assert.deepEqual(h.slice(1).map(r=>[r.reference,r.target,r.tooltip,r.display]),
          [['J9:K10',site,'View','Log'],['M11',site,undefined,undefined]]);
        assert.ok(h[1].relationshipId);
        assert.equal(h[1].relationshipId,h[2].relationshipId);
      }
    },s=>batch(s,link('A2',{location:'B2'}),link('J9:K10',{target:site,tooltip:'View',display:'Log'}),link('M11',{target:site})));
    reject(z,page,'rSurveyNotebook','rGone',/relationship/iu);
    reject(z,page,'ref="A2" r:id','ref="XFE5" r:id',/reference|outside/iu);
    const remove=doc(z);
    try{
      remove.apply(command('deleteHyperlink',{range:'A2'}));
      for(const mode of modes){
        const bytes=remove.compile({mode}).bytes,again=doc(bytes);
        try{
          assert.equal(ws(again).hyperlinks.length,0);
          assert.ok(!again.ast().source.relationships.some(r=>r.id==='rSurveyNotebook'));
          capture(unzipSync(bytes),page,'delete');
        }finally{again.close()}
      }
    }finally{remove.close()}
  });

  test(profile+' / 98 workbook and local names preserve supplied metadata, space handling and scope',()=>{
    const names=s=>s.ast().workbook.definedNames;
    const extra=' customMenu="Sources" description="Previous" help="Notes" statusBar="Pending" function="0" vbProcedure="false" xlm="0"'+
      ' functionGroupId="+007" shortcutKey="K" publishToServer="false" workbookParameter="true"';
    const raw=sample(98);
    capture(raw,book,'original');
    const z=edit(raw,book,'name="MoveScope"','name="MoveScope"'+extra);
    round('names',z,[book],(s,phase)=>{
      const [n,,local]=names(s);
      assert.deepEqual([n.customMenu,n.description,n.help,n.statusBar,n.shortcutKey],['Sources','Previous','Notes','Pending','K']);
      assert.deepEqual([n.function,n.vbProcedure,n.xlm,n.functionGroupId,n.publishToServer,n.workbookParameter],[false,false,false,7,false,true]);
      assert.equal(n.scope.kind,'workbook');
      assert.equal(n.hidden,phase==='edited');
      assert.equal(n.formula,phase==='edited'?"'Schedule'!$C$4":"'Schedule'!$C$3:$C$5");
      if(phase==='edited'){
        assert.equal(local.name,n.name);
        assert.equal(local.scope.sheetId,sheet2);
        assert.equal(local.comment,'Sheet only');
      }
    },s=>batch(s,define('MoveScope',"'Schedule'!$C$4",{hidden:true}),define('MoveScope',"'Review'!$A$1",{scopeSheetId:sheet2,comment:'Sheet only'})));
    for(const space of ['preserve','default']){
      const escaped=edit(z,book,'name="MoveScope"','name="MoveScope" xml:space="'+space+'"');
      const s=doc(escaped);
      try{
        s.apply(define('MoveScope'," 'Schedule'!$B$4 "));
        for(const mode of modes){
          const bytes=s.compile({mode}).bytes,again=doc(bytes);
          try{
            assert.equal(names(again)[0].xmlSpace,space);
            assert.equal(names(again)[0].formula," 'Schedule'!$B$4 ");
            const xml=text(unzipSync(bytes)[book]);
            native(profile,book,xml,false);
            parts.push(['space-'+space,book,xml]);
          }finally{again.close()}
        }
      }finally{s.close()}
    }
    reject(z,book,'name="RetiredScope"','name="movescope"',/duplicate/iu);
    reject(z,book,'name="RetiredScope"','name="RetiredScope" localSheetId="2"',/localSheetId/u);
    reject(z,book,'functionGroupId="+007"','functionGroupId="-2"',/functionGroupId/u);
    reject(z,book,'xlm="0"','xlm="bad"',/xlm/u);
    reject(z,book,'</x:definedName>','<x:no/></x:definedName>',/definedName/u);
    reject(z,book,'</x:definedNames>','<x:no/></x:definedNames>',/definedNames/u);
  });

  test(profile+' / chart sheet publication collection, insertion before extLst and safe patching',()=>{
    const p=s=>s.ast().workbook.sheets.find(v=>v.id===sheet2).specialSheet.webPublishItems;
    const raw=sample(44);
    capture(raw,chart,'original');
    const z=edit(raw,chart,'</x:chartsheet>','<x:extLst/></x:chartsheet>');
    const next=staged(z,[publish(records,sheet2)]);
    round('chart',next,[chart],(s,phase)=>{
      const items=p(s);
      assert.deepEqual(items.map(v=>v.sourceType),sources);
      assert.equal(items[4].title,phase==='edited'?'Overview':undefined);
      assert.deepEqual(items.map(v=>v.idNumber),records.map(item=>item.id));
    },s=>s.apply(publish([{id:5,title:'Overview'}],sheet2,true)));
    reject(next,chart,'sourceType="chart"','sourceType="invalid"',/source type/iu);
    reject(next,chart,'id="2" divId','id="1" divId',/duplicate/iu);
    reject(next,chart,'count="8"','count="7"',/count/iu);
    const session=doc(next);
    try{
      session.apply(publish(null,sheet2));
      for(const mode of modes){
        const bytes=session.compile({mode}).bytes,again=doc(bytes);
        try{
          assert.equal(p(again),undefined);
          capture(unzipSync(bytes),chart,'delete');
        }finally{again.close()}
      }
    }finally{session.close()}
  });

  test(profile+' / original 100 scenario and 101 protected ranges, children and legacy fields',()=>{
    round('original-scenario',sample(100),[second],(s,phase)=>{
      const first=ws(s,sheet2).scenarios.items[0];
      assert.deepEqual(first.inputs.map(v=>v.value),phase==='edited'?['15','2.5']:['12','2.5']);
      assert.equal(first.comment,'Authored contingency case');
    },s=>{
      const copy=structuredClone(ws(s,sheet2).scenarios);
      copy.items[0].inputs[0].value='15';
      s.apply(scenarios(copy,sheet2));
    });
    // Reuse only the two protected regions for Strict. 101 also has
    // proprietary one-based rich-value metadata in its originating package.
    const regions=text(originals[101][second]).match(/<x:protectedRanges>.*?<\/x:protectedRanges>/su)[0];
    const raw=strict?edit(sample(98),second,'</x:sheetData>','</x:sheetData>'+regions):sample(101);
    round('original-protection',raw,[second],s=>{
      assert.deepEqual(ws(s,sheet2).protectedRanges.map(v=>[v.name,v.ranges]),
        [['Survey supervisors',['B4:C4']],['Registry owner',['A6']]]);
    },s=>s.apply(set('AZ99',21)));
    const ranges=[{name:'Survey',ranges:['A1','B2:B5'],securityDescriptors:['D:(A;;GR;;;BU)','D:(A;;GR;;;WD)']}];
    const protect=ranges=>command('setProtectedRanges',{ranges});
    const z=staged(sample(98),[protect(ranges)]);
    round('protection',z,[page],(s,phase)=>{
      const r=ws(s).protectedRanges[0];
      assert.deepEqual(r.securityDescriptors,ranges[0].securityDescriptors);
      assert.deepEqual(r.ranges,phase==='edited'?['B3:B5']:ranges[0].ranges);
    },s=>s.apply(protect([{...ranges[0],ranges:['B3:B5']}])));
    if(!strict){
      const legacy=edit(z,page,'name="Survey"','name="Survey" password="ABCD" securityDescriptor="D:(A;;GA;;;WD)"');
      round('legacy',legacy,[page],s=>{
        const r=ws(s).protectedRanges[0];
        assert.equal(r.verifier.kind,'legacy');
        assert.equal(r.securityDescriptors.length,3);
      },s=>s.apply(set('J2',5)));
    }
    reject(z,page,'name="Survey"','name="Survey" algorithmName="Test"',/incomplete/u);
    const session=doc(z);
    try{refuse(session,protect([...ranges,{name:'survey',ranges:['C3']}]),/duplicate/iu)}
    finally{session.close()}
  });

  test(profile+' / invalid worksheet fields cannot be silently applied',()=>{
    const z=seeded();
    reject(z,page,'type="0" xmlBased','type="99" xmlBased',/registry/iu);
    reject(z,page,'key="站点"','key="Gauge"',/duplicate/iu);
    reject(z,page,'key="Gauge" val="007"','key="Gauge"',/value/iu);
    reject(z,page,'r="B12"','r="A10"',/duplicate/iu);
    reject(z,page,'name="Low"','name="peak"',/duplicate/iu);
    reject(z,page,'show="1" sqref','show="3" sqref',/index/u);
    reject(z,page,'val="27.2"','val="27.2" undone="unknown"',/boolean/u);
    reject(z,page,'numberStoredAsText="1"','numberStoredAsText="on"',/boolean/u);
    reject(z,page,'sourceRef="C10:D12"','',/sourceRef/iu);
    reject(z,page,'sourceObject="Object 5"','',/source object/iu);
    const s=doc(z);
    try{
      refuse(s,tags([{reference:'A1',tags:[{typeIndex:3}]}]),/registry/iu);
      refuse(s,watch('B9','B9'),/duplicate/iu);
      refuse(s,ignored([{ranges:['A1'],formula:'yes'}]),/boolean/iu);
      refuse(s,publish([records[0],records[0]]),/duplicate/iu);
      refuse(s,scenarios({...scenario,current:2}),/index|current/iu);
    }finally{s.close()}
  });

  test(profile+' / opaque extensions without URI, repeated private tokens and MCE preservation',()=>{
    const extension='<x:extLst><x:ext uri=" urn:private:a "><p:message xmlns:p="urn:private:local">First</p:message></x:ext>'+
      '<x:ext><p:application xmlns:p="urn:private:local"><p:item key="01">Second</p:item></p:application></x:ext>'+
      '<x:ext uri="urn:private:a"><p:payload xmlns:p="urn:private:local">Third</p:payload></x:ext>'+
      '<x:ext uri="1"><p:end xmlns:p="urn:private:local"/></x:ext></x:extLst>';
    const raw=sample(98);
    const first=edit(raw,book,'</x:workbook>',extension+'</x:workbook>');
    const z=edit(first,page,'</x:worksheet>',extension+'</x:worksheet>');
    const check=archive=>{
      for(const p of [book,page]){
        const extract=zip=>normalized(zip[p],p)[2].find(n=>Array.isArray(n)&&n[0][1]==='extLst');
        assert.deepEqual(extract(archive),extract(z));
      }
    };
    round('opaque',z,[book,page],s=>{
      const e=ws(s).extensions;
      assert.deepEqual(e.map(item=>item.uri),['urn:private:a',undefined,'urn:private:a','1']);
      assert.ok(e.every(item=>item.kind==='unknown'&&item.policy==='preserve-inert'));
      assert.equal(new Set(e.map(item=>item.id)).size,4);
    },s=>batch(s,set('J22','Kept'),define('NewRecord',"'Schedule'!$C$4")),check);
    reject(z,page,'<p:end xmlns:p="urn:private:local"/>','',/payload/u);
    reject(z,page,'</p:message>','</p:message><x:workbook/>',/payload/u);
    const blank=edit(z,page,extension,'<x:extLst/>');
    round('empty-extension-list',blank,[page],s=>assert.deepEqual(ws(s).extensions,[]),s=>s.apply(set('D22',5)));
    if(!strict){
      const table='xl/tables/soundings.xml',meta='xl/provenance-meta.xml';
      round('67',sample(67),[table,meta],s=>assert.ok(ws(s).tables.length),s=>s.apply(set('AZ99',29)),
        archive=>{for(const p of [table,meta])assert.deepEqual(archive[p],sample(67)[p])});
    }
  });

  test(profile+' / explicit local connection correction and typed import into a new sheet',()=>{
    const source='xl/calibration-connections.xml';
    const config=textEncoding=>({kind:'workbook.setConnection',connectionId:11,textEncoding});
    const request=(raw,name='Survey')=>({view:'textConnectionImport',connectionId:11,name,
      base64:Buffer.from(raw).toString('base64')});
    const settings=s=>s.ast().workbook.connections.find(c=>c.connectionId===11);
    const dataRows=request("header\nheader\nheader\n'北;站';31/12/2025|1.234,56\r\n'O''Brien';01/01/2026|12,5");
    for(const prefix of ['90-'+profile,...(strict?['110-strict']:[])]){
      const z=originals[prefix];
      const s=doc(z);
      try{
        capture(z,source);
        const settings0=settings(s);
        assert.equal(settings0.policy,'inert-no-auto-refresh');
        assert.deepEqual(settings0.conflictingTextEncodings,strict?['fileType','characterSet']:['fileType','characterSet','codePage']);
        const before=s.ast();
        assert.throws(()=>s.readWorkbookView(dataRows),/conflicting text/iu);
        assert.equal(s.ast(),before);
        refuse(s,config({fileType:'win',characterSet:'UTF-8'}),/exactly one/iu);
        refuse(s,config({characterSet:'bad-encoding'}),/encoding/iu);
        if(strict)refuse(s,config({codePage:65001}),/codePage/u);
        s.apply(config(strict?{characterSet:'UTF-8'}:{codePage:65001}));
        const corrected=settings(s);
        assert.equal(corrected.conflictingTextEncodings,undefined);
        assert.equal(corrected.textImport.firstRow,4);
        assert.equal(corrected.textImport.sourceFile,settings0.textImport.sourceFile);
        assert.deepEqual(corrected.textImport.fields.map(f=>f.type),['text','DMY']);
        const snapshot=s.ast(),result=s.readWorkbookView(dataRows);
        assert.equal(s.ast(),snapshot);
        assert.equal(result.encoding,'utf-8');
        assert.deepEqual(result.values.map(row=>[row[0],row[2]]),[['北;站',1234.56],["O'Brien",12.5]]);
        assert.ok(Number.isSafeInteger(result.values[0][1]));
        assert.equal(result.values[1][1]-result.values[0][1],1);
        assert.deepEqual(s.readWorkbookView(request('too\nshort')).commands,[]);
        assert.throws(()=>s.readWorkbookView(request("a\nb\nc\n'unclosed")),/unclosed/iu);
        assert.throws(()=>s.readWorkbookView({...dataRows,base64:'////'}));
        s.apply(result.commands[0]);
        const sheet=s.ast().workbook.sheets.at(-1);
        assert.ok(s.undo());
        assert.equal(s.ast(),snapshot);
        assert.ok(s.redo());
        for(const mode of modes){
          const bytes=s.compile({mode}).bytes,again=doc(bytes),archive=unzipSync(bytes);
          try{
            const current=settings(again);
            assert.deepEqual(current,corrected);
            assert.equal(read(again,'A1',sheet.id).value,'北;站');
            assert.equal(read(again,'B1',sheet.id).value,result.values[0][1]);
            assert.equal(read(again,'C2',sheet.id).value,12.5);
            capture(archive,source,'edited');
            capture(archive,sheet.partPath,'edited');
            const signatures={[source]:sha(archive[source]),[sheet.partPath]:sha(archive[sheet.partPath])};
            record.rounds.push({label:'text-'+prefix,phase:'edited',mode,hashes:signatures});
          }finally{again.close()}
        }
      }finally{s.close()}
    }
    const z=edit(originals['90-'+profile],source,/<textPr\b.*?<\/textPr>/su,
      '<textPr characterSet="UTF-8" delimited="false"><textFields count="3">'+
      '<textField type="text"/><textField position="3" type="skip"/><textField position="4"/></textFields></textPr>');
    const fixed=doc(z);
    try{
      const result=fixed.readWorkbookView(request('007|15.25\n170|13.5'));
      assert.deepEqual(result.values,[['007',15.25],['170',13.5]]);
      fixed.apply(result.commands[0]);
      const id=fixed.ast().workbook.sheets.at(-1).id;
      for(const mode of modes){
        const bytes=fixed.compile({mode}).bytes,again=doc(bytes);
        try{
          assert.equal(read(again,'A1',id).value,'007');
          assert.equal(read(again,'B2',id).value,13.5);
          capture(unzipSync(bytes),source,'edited');
        }finally{again.close()}
      }
    }finally{fixed.close()}
  });

  test(profile+' / native worksheet reference and formula hosts follow an inserted row together',()=>{
    const z=staged(sample(98),[
      {...set('D10',null),formula:{kind:'normal',text:'C10+1'}},
      command('setDataValidation',{source:'base',ranges:['D10:D11'],type:'whole',operator:'between',formula1:'B10',formula2:'B12'}),
      command('setConditionalFormattingRule',{ranges:['F10:F12'],priority:1,type:'expression',formulas:['C10>0'],
        stopIfTrue:false,format:{fill:'#FF9900'}}),
      link('I11:J11',{location:'B13'}),
      command('setProtectedRanges',{ranges:[{name:'FieldArea',ranges:['K10:K12','L15']}]}),
      define('Pressure','Schedule!$C$10:$C$11'),
    ]);
    round('references',z,[page,book],(s,phase)=>{
      const w=ws(s),shifted=phase==='edited';
      const [dv]=w.dataValidations,[rule]=w.conditionalFormattingRules,[ref]=w.hyperlinks;
      assert.deepEqual([dv.ranges[0],dv.formula1,dv.formula2],shifted?['D11:D12','B11','B13']:['D10:D11','B10','B12']);
      assert.deepEqual([rule.ranges[0],rule.formulas[0]],shifted?['F11:F13','C11>0']:['F10:F12','C10>0']);
      assert.deepEqual([ref.reference,ref.location],shifted?['I12:J12','B14']:['I11:J11','B13']);
      assert.deepEqual(w.protectedRanges[0].ranges,shifted?['K11:K13','L16']:['K10:K12','L15']);
      assert.equal(read(s,shifted?'D11':'D10').formula.text,shifted?'C11+1':'C10+1');
      assert.equal(s.ast().workbook.definedNames.find(n=>n.name==='Pressure').formula,
        shifted?'Schedule!$C$11:$C$12':'Schedule!$C$10:$C$11');
    },s=>s.apply(command('insertRows',{beforeRow:9,count:1})));
  });

  test(profile+' / mapped cells and columns in 81, native import transaction and unknown type names',async()=>{
    const z=sample(81);
    const input={view:'xmlMap',action:'import',mapId:'1',
      base64:readFileSync(resolve(fx,'xlsx-81-harbor-xml-import.xml')).toString('base64')};
    const source=doc(z);
    let plan;
    try{plan=await source.readWorkbookView(input)}finally{source.close()}
    assert.equal(plan.matched,7);
    round('map',z,[single,mapped],(s,phase)=>{
      if(phase==='edited'){
        assert.equal(read(s,'B5').value,27.625);
        assert.equal(read(s,'A4',sheet2).value,'0007');
        assert.equal(read(s,'C5',sheet2).value,false);
      }
    },s=>batch(s,...plan.commands));
    for(const [p,prior] of [[single,'decimal'],[mapped,'string']]){
      const bad=doc(edit(z,p,'xmlDataType="'+prior+'"','xmlDataType="userDefined"'));
      try{
        const before=bad.ast();
        await assert.rejects(()=>bad.readWorkbookView(input),/xmlDataType|binding|unavailable/iu);
        assert.equal(bad.ast(),before);
        record.diagnostics.push({p,from:prior,to:'userDefined'});
      }finally{bad.close()}
    }
  });
}

for(const {profile,record,parts} of variants){

  test(profile+' / every declared parent of an extension list or reference, including inherited formulas',{
    skip:ecma&&iso?false:'Set both schema roots for the declaration matrix'
  },async()=>{
    const {getOoxmlAttribute,setOoxmlAttribute,ooxmlName,firstOoxmlElement,serializeOoxmlXml}=await installed('document/dist/opc/ooxml/xmlAst.js');
    const {parseXlsxCellReference:cell,parseXlsxCellRangeReference:range,parseXlsxSequenceOfReferences:list}=await installed('document/dist/xlsx/cell-reference.js');
    const {parseXlsxFormula:parse,serializeXlsxFormula:print}=await installed('document/dist/xlsx/formula-language.js');
    const {processMarkupCompatibility}=await installed('document/dist/opc/ooxml/mce.js');
    const {SUPPORTED_XLSX_NAMESPACES}=await installed('document/dist/opc/ooxml/namespaces.js');
    const probes=edits=>{
      const file=fileURLToPath(new URL('../xlsx-reference-hosts.py',import.meta.url));
      const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',[file,ecma,iso,profile],
        {input:JSON.stringify(edits),encoding:'utf8',maxBuffer:8*1024*1024});
      assert.equal(result.status,0,result.stderr);
      return JSON.parse(result.stdout);
    };
    const next={},counts={},rejections={};
    const checks={
      ST_CellRef:[cell,'XFD1048576',['A0','B4:B5','XFE1','XFD1048577']],
      ST_Ref:[range,'C4:F7',['A0','B3:A1','A1:B2:C3','XFE1']],
      ST_Sqref:[list,'A1 B3:C4 XFD1048576',['','A1 B0','A2:B1','A1,C2']],
      ST_Formula:[parse,'SUM(A1:B2)+1',['SUM(','1+']],
    };
    for(const p of probes({})){
      counts[p.target]=(counts[p.target]??0)+1;
      const tree=parseOoxmlXml(p.xml,p.label);
      const node=tree.children.find(c=>c.kind==='element'),ns=node.name.namespaceUri;
      if(p.target==='CT_ExtensionList'){
        const list=firstOoxmlElement(node,ns,p.name);
        const before=serializeOoxmlXml(processMarkupCompatibility(tree,SUPPORTED_XLSX_NAMESPACES));
        for(const value of ['raw0','raw1','raw2'])assert.ok(before.includes(value),p.label);
        const xml=serializeOoxmlXml(tree);
        assert.equal(serializeOoxmlXml(parseOoxmlXml(xml,p.label)),xml);
        list.children.reverse();
        next[p.label]=serializeOoxmlXml(tree);
        assert.ok(next[p.label].indexOf('raw2')<next[p.label].indexOf('raw0'));
        continue;
      }
      const [fn,changed,invalid]=checks[p.target];
      const target=p.kind==='element'?firstOoxmlElement(node,ns,p.name):node;
      const get=e=>p.kind==='attribute'?getOoxmlAttribute(e,'',p.name):e.children[0].value;
      fn(get(target));
      const write=value=>{
        if(p.kind==='attribute')setOoxmlAttribute(target,ooxmlName('',p.name,''),value);
        else target.children[0].value=value;
        return serializeOoxmlXml(tree);
      };
      const reopen=xml=>{
        const parent=parseOoxmlXml(xml,p.label).children.find(c=>c.kind==='element');
        return get(p.kind==='element'?firstOoxmlElement(parent,ns,p.name):parent);
      };
      for(const bad of invalid){
        const raw=reopen(write(bad));
        assert.equal(raw,bad);
        assert.throws(()=>fn(raw),p.label+' '+bad);
      }
      rejections[p.label]=invalid;
      let value=changed;
      if(p.target==='ST_Formula'){
        value=print(parse(({macro:'LocalProcedure',linkedCell:'$A$1',listFillRange:'$B$2:$B$8'})[p.name]??changed));
      }
      const serialized=write(value);
      const current=reopen(serialized);
      assert.equal(current,value);
      assert.deepEqual(fn(current),fn(value));
      next[p.label]=serialized;
    }
    const results=probes(next);
    assert.equal(Object.keys(next).length,results.length);
    assert.equal(counts.CT_ExtensionList,68);
    assert.equal(counts.ST_CellRef,profile==='strict'?16:17);
    assert.deepEqual([counts.ST_Ref,counts.ST_Sqref,counts.ST_Formula],[22,7,12]);
    record.directSites={counts,rejections,results:results.map(({xml,...r})=>r)};
  });

  test(profile+' / complete parts, declaration differences and schema controls',{
    skip:ecma&&iso?false:'Set MOKREW_XLSX_SCHEMA_ROOT and MOKREW_XLSX_2026_SCHEMA_ROOT for local schema checks'
  },()=>{
    const helper=fileURLToPath(new URL('../xlsx-worksheet-records-schema.py',import.meta.url));
    const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',[helper,ecma,iso,profile],
      {input:JSON.stringify(parts),encoding:'utf8',maxBuffer:128*1024*1024});
    assert.equal(result.status,0,result.stderr);
    const [summary,checks]=JSON.parse(result.stdout);
    for(const [p,tag,label,xml,valid] of checks){
      try{native(profile,p,xml,valid)}
      catch(e){throw new Error([profile,p,tag,label,e.message].join(' '))}
    }
    for(const [t,v] of Object.entries(summary.hosts))if(t.startsWith('CT_'))assert.ok(v.valid&&v.invalid,t);
    record.schemas={...summary,nativeChecks:checks.length};
  });
}
after(()=>{
  if(output&&variants.every(({record})=>record.schemas?.nativeChecks&&record.rounds.length>=48&&record.directSites))
    writeFileSync(output,JSON.stringify(stats,null,2)+'\n');
});
