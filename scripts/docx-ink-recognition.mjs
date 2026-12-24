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
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {baseName} from './docx-gvml-fixture.mjs';

export const book=[baseName],part='customXml/tidal-ink.xml';
export const recognition={interpretationId:'E0000000-0000-4000-9000-000000000001',alternatives:['Gauge','Gauze'],groupId:'linework',type:'inkDrawing',shapeName:'Gauge',
  id:'{545A551D-EB21-40E9-B2D7-A7CFD351C157}',properties:[{type:'{13D1A24C-0DEE-422D-8F94-3FF8A078E557}',bytes:3}]};
const emma='http://www.w3.org/2003/04/emma',ctx='http://schemas.microsoft.com/ink/2010/main';
const sha=b=>createHash('sha256').update(b).digest('hex');
const marker='<rec:context xmlns:rec="'+ctx+'" type="inkDrawing" id="'+recognition.id+'" shapeName="Gauge">'+
  '<rec:property type="'+recognition.properties[0].type+'">0BA47F</rec:property></rec:context>';
const mode=' e:mode="ink" e:medium="tactile"';
const interpretation='<e:interpretation id="'+recognition.interpretationId+'"'+mode+'>';
const direct='<annotationXML>'+interpretation.replace('<e:interpretation','<e:interpretation xmlns:e="'+emma+'"')+
  marker+'<item:name xmlns:item="urn:gauges">Tidal</item:name></e:interpretation></annotationXML>';
const wrapped='<annotationXML><e:emma xmlns:e="'+emma+'" version="1.0">'+interpretation+marker+'</e:interpretation>'+
  '<e:one-of id="readings" disjunction-type="recognition">'+
  recognition.alternatives.map((value,i)=>'<e:interpretation id="guess'+i+'"'+mode+' e:confidence="'+(i?'0.31':'0.95')+'">'+
    '<e:literal>'+value+'</e:literal></e:interpretation>').join('')+'</e:one-of></e:emma></annotationXML>';
export function inkCopy(input,modify=s=>s,extension=false){
  const group='<traceGroup xml:id="linework">'+(extension?direct:wrapped);
  assert.equal(sha(input),'20d6721f2d3418b1c599b7e249899b94c78bf4e0d0edc9cbf9d3e91a5048d25d');
  const entries=unzipSync(input);
  const xml=strFromU8(entries[part]);
  const next=xml.replace(/<traceFormat .*?<\/traceFormat>/u,'<context xml:id="northern"><inkSource xml:id="gaugePen">$&</inkSource></context>'+
      '<context xml:id="feeder" contextRef="#northern"/>')
    .replace('<channel name="T" type="decimal" units="ms"/>','<channel name="T" type="integer"/>')
    .replace(/<context xml:id="northern" traceFormatRef=.*?\/>\s*<context xml:id="feeder" contextRef="#northern"\/>/u,'')
    .replace('<trace xml:id="sluice"',group+'<trace xml:id="sluice" brushRef="#blue"')
    .replace('<trace xml:id="penTravel"','</traceGroup><trace xml:id="penTravel" brushRef="#blue"');
  assert.ok(next.includes(group) && next.includes('</traceGroup>'));
  entries[part]=strToU8(modify(next));
  return zipSync(entries);
}
export function checkInk(bytes,input){
  const before=unzipSync(input),after=unzipSync(bytes);
  assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
  assert.deepEqual(Object.keys(before).filter(k=>sha(before[k])!==sha(after[k])),[part]);
  const xml=strFromU8(before[part]);
  assert.ok(xml.includes(marker));
  assert.ok(xml.includes(wrapped)||xml.includes(direct));
  assert.equal(strFromU8(after[part]),xml.replace(xml.includes(wrapped)?wrapped:marker,''));
  return {input:sha(input),output:sha(bytes),part};
}
export const command=removeRecognition=>({kind:'word.updateInk',drawingId:'70',removeRecognition});
export const drawing=w=>w.blocks.find(b=>b.drawingId==='70');
export const state=ink=>{
  const {contexts,traces,brushes,traceFormats,bounds,recognitions=[]}=ink;
  assert.deepEqual(contexts.map(p=>p.id),['northern','feeder']);
  assert.deepEqual(traces.map(p=>p.id),['sluice','levee','penTravel']);
  assert.deepEqual(brushes.map(p=>p.id),['blue','rust']);
  assert.deepEqual(traces[0].points.map(p=>p.pressure),[0.62,0.83,0.48,0.5]);
  return {contexts,traces,brushes,traceFormats,bounds,recognitions};
};
