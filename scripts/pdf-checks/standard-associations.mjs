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
import {after} from 'node:test';
import {verify} from './support/standard-verify.mjs';
import assert from 'node:assert/strict';
import {out, compile, engine, read, sha} from './support/runtime.mjs';
import {apply, ref, entries, patch, obj, strict, annotations, candidate, exercise} from './support/standard-session.mjs';

const {pdfDocumentPartIndex}=await engine('document/pdfDocumentPartStructure');
const {readPdfAttachmentResource}=await engine('document/pdfAttachmentStructure');
const {readPdfXmpPacket}=await engine('document/pdfXmpPacket');
const scale={operation:'updateShapeAnnotation',shapeType:'Line',pageNumber:1,
    annotationId:'annot:12:0',geometry:[100,460,160,540],calibration:{unit:'cm',unitPerPoint:0.35}};
exercise('S04-008',candidate(77),scale,(a,changed)=>{
    const line=entries(a,12);
    const measure=entries(a,line.Measure);
    const [distance,area,feet]=annotations(a).map(x=>x.measurement);
    assert.deepEqual([distance.value,distance.unit,distance.unitPerPoint,distance.factor],
        changed?[35,'cm',.35,1]:[3.4,'m',.05,1]);
    assert.deepEqual([area.value,area.unit,feet.value],[14.4,'m^2',1.40625]);
    assert.deepEqual(entries(a,14).Measure,ref(8));
    if(changed){
        assert.equal(entries(a,measure.X[0]).C,.35);
        assert.equal(entries(a,measure.D[0]).C,1);
        assert.equal(measure.Y,undefined);
        assert.equal(measure.CYX,undefined);
        assert.equal(line.Cap,true);
    }
    return {distance,area,feet,geometry:line.L,ratio:measure.R};
},s=>{
    for(const unitPerPoint of [0,-1,NaN])assert.throws(()=>s.apply({...scale,calibration:{unit:'cm',unitPerPoint}}),/positive scale/);
});

const manifest='embedded-file:8:0:UF';
const bytes=q=>Buffer.from('item,weight\ncrane,'+q+'\n');
const files=a=>read(a,{scope:'attachments'}).items;
exercise('S04-015',candidate(44),{operation:'updateAttachment',attachmentId:manifest,
    filename:'清单-北.csv',dataBase64:bytes(31).toString('base64'),contentType:'text/csv'},(a,changed)=>{
    const entry=files(a).find(v=>v.id===manifest);
    const spec=entries(a,8),ef=entries(a,spec.EF);
    const payload=readPdfAttachmentResource(a.model,manifest).bytes;
    assert.deepEqual(payload,bytes(changed?31:18));
    assert.equal(entry.filename,changed?'清单-北.csv':'manifest.csv');
    assert.deepEqual(ef.F,ef.UF);
    assert.equal(a.model.resolve(ef.DOS).data.toString(),'platform version');
    assert.deepEqual(entries(a,11).FS,ref(8));
    assert.deepEqual(readPdfAttachmentResource(a.model,'embedded-file:14:0:UF').bytes,bytes(18));
    return {id:entry.id,display:entry.filename,filename:spec.F,unicode:spec.UF,stream:ef.UF,payload:sha(payload)};
});
const attachToSecond=src=>{
    const ast=strict(src),page=ast.model.getPages()[1].pageRef;
    assert.equal(entries(ast,page).AF,undefined);
    return compile(apply(ast,{objects:[patch(ast,page,{AF:[ref(14)]})]}));
};
exercise('S04-016',candidate(44,attachToSecond),{operation:'updateAttachment',attachmentId:'embedded-file:14:0:UF',association:'Source'},(a,changed)=>{
    const byPage=a.model.getPages().map(p=>p.dict.entries.AF.map(v=>[v.objectNumber,entries(a,v).AFRelationship.value]));
    const relation=changed?'Source':'Alternative';
    assert.deepEqual(byPage,[[[8,'Data'],[12,'Supplement']],[[14,relation]]]);
    const links=files(a).map(v=>[v.filename,v.association,v.associations.filter(x=>x.scope==='page').map(x=>x.pageNumber)]).sort();
    assert.deepEqual(links,[['manifest.csv','Data',[1]],['mirror.csv',relation,[2]],['object-note.txt','Source',[]],['page-auxiliary.txt','Supplement',[1]]]);
    return {links,byPage};
},s=>assert.throws(()=>s.apply({operation:'updateAttachment',attachmentId:'embedded-file:12:0:F',association:null}),/require an AFRelationship/));

const original='Harbor XMP index',updated='码头归档 & Pier <3>';
function coincidentTitle(src){
    const ast=strict(src),initial=ast.model.resolve(ref(8));
    const data=Buffer.from(initial.data.toString().replace('Hafenakte',original).replace('base:Keywords=', 'survey:Region="West" base:Keywords='));
    return compile(apply(ast,{objects:[obj(8,{...initial,data})]}));
}
for(const same of [false,true]){
    exercise('S04-021'+(same?'-equal':''),candidate(43,same?coincidentTitle:undefined),
        {operation:'setCatalogMetadata',xmp:{title:updated}},(a,changed)=>{
            const packet=a.model.resolve(a.model.catalog.entries.Metadata).data;
            const xml=packet.toString(),data=readPdfXmpPacket(packet);
            assert.equal(data.properties.title,changed?updated:original);
            const german=xml.match(/xml:lang="de-DE">([^<]*)</)?.[1];
            assert.equal(german,same?original:'Hafenakte');
            if(same)assert.match(xml,/survey:Region="West"/);
            assert.match(xml,/<survey:SurveyId>HARBOR-43<\/survey:SurveyId>/);
            assert.match(xml,/xmlns:survey="https:\/\/example.invalid\/ns\/survey"/);
            assert.match(xml,/港湾文書/);
            assert.equal(readPdfXmpPacket(a.model.resolve(ref(8)).data).properties.title,original);
            return {german,data,pagePacket:sha(a.model.resolve(ref(8)).data)};
        });
}
const ranges=[{id:'dpart:10:0',start:1,end:2},{id:'dpart:11:0',start:3,end:3}];
exercise('S04-022',candidate(45),{operation:'setDocumentPartRanges',ranges},(a,changed)=>{
    const {nodes,pageLinks,issues,rootNodeId}=pdfDocumentPartIndex(a.model).snapshot;
    assert.deepEqual(issues,[]);
    assert.equal(rootNodeId,'dpart:9:0');
    assert.equal(nodes[1].metadata.Copies,18);
    assert.deepEqual(nodes.slice(1).map(n=>[n.pageStart,n.pageEnd]),changed?[[1,2],[3,3]]:[[1,1],[2,3]]);
    assert.deepEqual(pageLinks.map(p=>p.partRef),['10:0',changed?'10:0':'11:0','11:0']);
    assert.ok(pageLinks.every(p=>p.verified));
    return {nodes,pageLinks};
},s=>assert.throws(()=>s.apply({operation:'setDocumentPartRanges',ranges:ranges.slice(0,1)}),/every page once/));
console.log('6 document sessions passed');

after(() => verify('associations', out));
