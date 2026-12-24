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
import { installed } from '../../document-check.mjs';
import assert from 'node:assert/strict';
import { join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import { chartObjects } from './chart-objects.mjs';
import { chartPart, book } from '../../docx-chart-axis-cases.mjs';

const layer='word/drawings/inspection-overlay.xml';
const type='application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml';
const rels='word/charts/_rels/inspection-pressure.xml.rels',doc='word/document.xml',docRels='word/_rels/document.xml.rels';
const link='<c:userShapes r:id="overlay"/>';
const ref='<c:chart r:id="inspection"/>';
const artist=(n,name)=>'<cdr:sp><cdr:nvSpPr><cdr:cNvPr id="'+n+'" name="'+name+'"/><cdr:cNvSpPr/></cdr:nvSpPr><cdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></cdr:spPr></cdr:sp>';
const point=(tag,x,y)=>'<cdr:'+tag+'><cdr:x>'+x+'</cdr:x><cdr:y>'+y+'</cdr:y></cdr:'+tag+'>';
const anchor=(x,y,toX,toY,name)=>'<cdr:relSizeAnchor>'+point('from',x,y)+point('to',toX,toY)+artist(45,name)+'</cdr:relSizeAnchor>';
const first=anchor(.125,.125,.25,.375,'Gate'),last=anchor(.25,.25,.375,.5,'Intake');
const second='<cdr:absSizeAnchor>'+point('from',0,1)+'<cdr:ext cx="127000" cy="254000"/>'+artist(46,'Datum')+'</cdr:absSizeAnchor>';
const ids={ref:['GC-004','GC-210'],drawing:['GC-004','GC-209']};
export {layer,point};
export function chartLayer(template){
  const templateParts=unzipSync(template);
  const chart=strFromU8(templateParts[chartPart]);
  const uri=chart.match(/xmlns:c="([^"]+)"/u)[1],attr=chart.match(/xmlns:r="([^"]+)"/u)[1],main=chart.match(/xmlns:a="([^"]+)"/u)[1];
  const attach='<Relationship Id="overlay" Type="'+attr+'/chartUserShapes" Target="../drawings/inspection-overlay.xml"/>';
  const svg=s=>'<c:userShapes xmlns:c="'+uri+'" xmlns:cdr="'+uri+'Drawing" xmlns:a="'+main+'" xmlns:r="'+attr+'">'+s+'</c:userShapes>';
  const graphic=svg(first+second),relsXml=strFromU8(templateParts[rels]).replace('</Relationships>',attach+'</Relationships>');
  const chartXml=chart.replace('</c:chartSpace>',link+'</c:chartSpace>');
  const docXml=strFromU8(templateParts[doc]);
  assert.ok(docXml.includes(ref)&&relsXml.includes(attach));
  const setup={
    ...templateParts,[chartPart]:strToU8(chartXml),[rels]:strToU8(relsXml),[layer]:strToU8(graphic),
    '[Content_Types].xml':strToU8(strFromU8(templateParts['[Content_Types].xml']).replace('</Types>',
      '<Override PartName="/'+layer+'" ContentType="'+type+'"/></Types>')),
  };
  return {uri,attr,main,svg,graphic,relsXml,chartXml,docXml,setup};
}
export async function chartDrawingCases({template,family,out,report,iso,otherPart,id,history,sha}){
  const {uri,attr,main,svg,graphic,relsXml,chartXml,docXml,setup}=chartLayer(template);
  const localized=svg('').replace('<c:userShapes ','<c:userShapes r:id="overlay" ');
  const misplaced=link.replace('/>','><c:chart/></c:userShapes>');
  const examples=[
    {name:'overlay-rename',ids:ids.drawing,operation:{userShape:{id:'45',expectedName:'Gate',name:'Intake',position:{x:.25,y:.25}}},next:graphic.replace(first,last)},
    {name:'overlay-absolute',ids:['GC-209'],operation:{userShape:{id:'46',expectedName:'Datum',name:'Bench',position:{x:.5,y:.5}}},
      next:graphic.replace(point('from',0,1),point('from',.5,.5)).replace('name="Datum"','name="Bench"')},
    {name:'body-reference',ids:ids.ref,operation:{title:'Gate readings'},nextTitle:'Gate readings'},
    {name:'overlay-empty',ids:['GC-209'],scene:svg('')},
    {name:'wrong-link-as-root',ids:ids.drawing,scene:localized,invalid:layer,issue:'chart-drawing-structure',reject:true},
    {name:'overlay-invalid-anchor',ids:['GC-209'],scene:svg('<cdr:relSizeAnchor/>'),invalid:layer,issue:'chart-drawing-structure',reject:true},
    {name:'overlay-marker-low',ids:['GC-209'],scene:svg(anchor(-.1,0,.7,.8,'Gate')),invalid:layer,issue:'chart-drawing-structure',reject:true},
    {name:'overlay-marker-high',ids:['GC-209'],scene:svg(anchor(.1,0,1.1,.8,'Gate')),invalid:layer,issue:'chart-drawing-structure',reject:true},
    {name:'overlay-link-no-id',ids:ids.drawing,link:'<c:userShapes/>',invalid:chartPart,issue:'chart-drawing-relationship',reject:true},
    {name:'overlay-link-body',ids:ids.drawing,link:misplaced,invalid:chartPart,issue:'chart-drawing-relationship',reject:true},
    {name:'overlay-link-type',ids:ids.drawing,relation:relsXml.replace('/chartUserShapes','/chart'),issue:'chart-drawing-relationship',reject:true},
    {name:'body-chart-no-id',ids:ids.ref,ref:'<c:chart/>',invalid:'host',issue:'chart-reference',reject:true},
    {name:'body-chart-as-plot',ids:ids.ref,ref:'<c:chart r:id="inspection"><c:plotArea/></c:chart>',invalid:'host',issue:'chart-reference',reject:true},
    {name:'body-chart-misplaced',ids:ids.ref,host:docXml.replace('uri="'+uri+'"','uri="'+main+'"'),issue:'chart-host',reject:true},
    {name:'body-chart-other-uri',ids:ids.ref,ref:'<q:chart xmlns:q="urn:review" r:id="inspection"/>',issue:'chart-namespace',reject:true},
  ];
  examples.push(...chartObjects({svg,point,second,layer}));
  for (const sample of examples) {
    const {name,issue,invalid,operation}=sample;
    const host=sample.host??docXml.replace(ref,sample.ref??ref);
    const media={...setup,[doc]:strToU8(host),[layer]:strToU8(sample.scene??graphic),
      [rels]:strToU8(sample.relation??relsXml),[chartPart]:strToU8(chartXml.replace(link,sample.link??link))};
    const input=Buffer.from(zipSync(media,{level:1,mtime:new Date(2025,0,1)}));
    const row={family,name,ids:sample.ids,valid:!issue,issue,operation,stages:{}};
    let s;
    const check=async(stage,bytes)=>{
      s?.close();
      const f=join(out,family+'-'+name+'-'+stage+'.docx');
      writeFileSync(f,bytes);
      s=open(f,readFileSync(f));assert.deepEqual(s.save(),bytes);
      const changed=stage==='edit';
      const parts=unzipSync(bytes),view=strFromU8(parts[chartPart]);
      assert.deepEqual(parts[doc],media[doc]);assert.deepEqual(parts[docRels],media[docRels]);
      assert.deepEqual(parts[rels],media[rels]);assert.deepEqual(parts[book],media[book]);
      assert.equal(view,changed&&sample.nextTitle?chartXml.replace('Valve pressure by batch',sample.nextTitle):strFromU8(media[chartPart]));
      assert.equal(strFromU8(parts[layer]),changed&&sample.next?sample.next:strFromU8(media[layer]));
      const refRoot=(sample.ref??ref).replace(':chart',':chart xmlns:c="'+uri+'" xmlns:r="'+attr+'"');
      const stamp={hash:sha(bytes),chartHash:sha(parts[chartPart]),controlHash:sha(parts[otherPart]),scene:sha(parts[layer]),host:sha(parts[doc]),
        rels:sha(parts[rels]),docRels:sha(parts[docRels]),v2016:[],...(iso?{v2026:[]}:{})};
      for(const [api,k] of [[{validateOoxmlSchema},'v2016'],[iso,'v2026']]){
        if(!api)continue;
        const list=new Map([[layer,parts[layer]],[chartPart,parts[chartPart]],['host',strToU8(refRoot)]]);
        const result=api.validateOoxmlSchema(list,[...list.keys()].map(path=>({path,contentType:'application/xml'})),family);
        assert.equal(result.checkedParts,sample.issue==='chart-namespace'?2:3,name+JSON.stringify(result.issues));
        const bad=[...new Set(result.issues.map(e=>e.part))];assert.deepEqual(bad,invalid?[invalid]:[],name+JSON.stringify(result.issues));
        stamp[k]=result.issues.map(e=>e.part+':'+e.xpath);
      }
      if(invalid===layer||invalid===chartPart)assert.ok((await s.validateSchema(undefined,invalid)).issueCount>0,name);
      const diagnostics=s.ast().word.partDiagnostics?.filter(q=>q.code===issue)??[];
      if(issue)assert.ok(diagnostics.length,name+' '+JSON.stringify(s.ast().word.partDiagnostics));
      stamp.diagnostics=diagnostics;
      if(!issue){
        const model=s.read({scope:'charts',id:'11'}).word.chart;
        assert.equal(model.title,changed&&sample.nextTitle?sample.nextTitle:'Valve pressure by batch');
        assert.equal(model.userShapes.relationshipId,'overlay');assert.equal(model.userShapes.partPath,layer);
        if(sample.inspect)sample.inspect(model.userShapes,changed);
        else if(sample.scene)assert.equal(model.userShapes.count,0);
        else {
          const [a,b]=model.userShapes.members;
          assert.equal(model.userShapes.count,2);
          const moved=changed&&name==='overlay-rename';
          assert.equal(a.name,moved?'Intake':'Gate');
          assert.deepEqual(a.from,moved?{x:.25,y:.25}:{x:.125,y:.125});assert.deepEqual(a.to,moved?{x:.375,y:.5}:{x:.25,y:.375});
          assert.equal(b.name,changed&&name==='overlay-absolute'?'Bench':'Datum');
          assert.deepEqual(b.extentEmu,{width:127000,height:254000});
          assert.deepEqual(b.from,changed&&name==='overlay-absolute'?{x:.5,y:.5}:{x:0,y:1});
        }
        stamp.model=model.userShapes;
      }
      row.stages[stage]=stamp;
    };
    const update=(drawingId,values)=>({kind:'word.updateChart',drawingId,...values});
    const refuse=command=>{
      const before=s.ast(),state=s.state(),original=s.save();
      assert.throws(()=>s.apply(command));assert.equal(s.ast(),before);assert.deepEqual(s.state(),state);assert.deepEqual(s.save(),original);
    };
    try{
      await check('input',input);
      if(sample.reject)refuse(update('11',name.startsWith('body-')?{title:'Other'}:examples[0].operation));
      if(name==='overlay-rename'){
        for(const patch of [{id:'122'},{expectedName:'changed'},{name:''},{position:{x:.8,y:1.1}}])
          refuse(update('11',{userShape:{...operation.userShape,...patch}}));
      }
      await check('near',history(s,update(id,{title:'Control revised'})));
      assert.notEqual(row.stages.input.controlHash,row.stages.near.controlHash);
      if(operation){
        await check('edit',history(s,update('11',operation)));
        assert.equal(row.stages.near.controlHash,row.stages.edit.controlHash);
        assert.notEqual(row.stages.edit.hash,row.stages.near.hash);
      }
      report.cases.push(row);
    }catch(error){
      console.error(name,error.message.slice(0,240));
      report.errors.push({name,family,error:error.message.slice(0,240),at:error.stack.split('\n').find(l=>l.includes('/scripts/'))});
    }finally{s?.close()}
  }
}
