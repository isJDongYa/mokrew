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
import {installed} from '../document-check.mjs';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync, writeFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {verifier, setup, out, read, save, sample, sha} from './support/runtime.mjs';
import {apply, strict, dict, name, obj, patch, entries, ref, fileFor} from './support/standard-session.mjs';

const {writePdfWithFullCrossReference:fresh}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const original=strict(sample(fileFor(47)));
const survey=strict(sample('arlington-geo-review/pdf-harbor-geo-markup-and-review-v20.pdf'));
const right=strict(sample(fileFor(77)));
const geo=entries(survey,entries(survey,survey.model.getPages()[0].dict.entries.VP[0]).Measure);
const physical=entries(right,8);
const xy=[48,100,208,340],other=[248,100,408,340];
const pages=[ref(12),ref(13)];
const content=Buffer.from('q 0.83 0.92 1 rg 48 100 160 240 re f 1 0.93 0.78 rg 248 100 160 240 re f Q\n'+
    'BT /F1 14 Tf 58 260 Td (Harbor / EPSG 4326) Tj 200 0 Td (Survey / m and cm) Tj ET\n','latin1');
const vp=(label,BBox,n)=>dict({Type:name('Viewport'),Name:label,BBox,Measure:ref(n)});
function seed(change={},box=other){
    const tree=apply(original,{objects:[
        patch(original,5,{VP:pages,Contents:ref(14)}),
        obj(10,dict({...geo,PDU:[name('M'),name('SQM'),name('DEG')],...change})),
        obj(11,dict({...physical,X:[dict(entries(right,6)),physical.X[1]],D:[physical.D[0],dict(entries(right,7))],O:[248,100]})),
        obj(12,vp('Harbor',xy,10)),obj(13,vp('Grid',box,11)),
        obj(14,{kind:'stream',data:content,dict:dict({Length:content.length})}),
    ]});
    return fresh([...tree.model.objects.values()].map(e=>obj(ref(e.objectNumber,e.generationNumber),e.value)),{Root:ref(1)},'2.0');
}
const src=seed(),file='pdf-viewport-dual-'+sha(src).slice(0,12)+'.pdf';
writeFileSync(join(out,file),src);
const location=[88,160,168,280],site=[268,160,316,240],cross=[88,160,268,160];
const measure=(bytes,measurePath=location,measureKind='distance')=>read(strict(bytes),{scope:'page',page:3,measurePath,measureKind,space:'user'}).measurement;
const controls={};
for (const [label,change,reason,box] of [
    ['missing',{LPTS:null},'unsupported-calibration'],
    ['mismatch',{GPTS:geo.GPTS.slice(0,-2)},'unsupported-calibration'],
    ['inverted',{LPTS:[0,0,0,.5,0,1,0,.25]},'unsupported-calibration'],
    ['overlap',{},'ambiguous-viewport',xy],
    ['bounds',{Bounds:[0,0,0,1,.6,1,.6,0]},'no-single-viewport'],
    ['concave',{Bounds:[0,0,0,1,.4,1,.4,.25,.6,.25,.6,1,1,1,1,0]},'no-single-viewport']
]){
    const v=measure(seed(change,box));
    assert.equal(v.reason,reason,label);
    assert.ok(!v.geospatial && !v.calibrated && v.paper.value>0);
    controls[label]=v;
}
const rectangular=measure(seed({GPTS:[10,175,14,175,14,-177,10,-177]}));
assert.deepEqual(rectangular.geospatial.points,[{latitude:11,longitude:177},{latitude:13,longitude:-179}]);
const planar=dict({Type:name('PROJCS'),EPSG:32635});
const projected=measure(seed({GCS:planar,PCSM:[80,0,0,0,160,0,0,0,1,300000,6650000,0]}));
assert.deepEqual(projected.geospatial.points,[{easting:300020,northing:6650040},{easting:300060,northing:6650120}]);
const trapezoid=measure(seed({GCS:planar,GPTS:[10,10,10,90,100,90,90,10]}));
assert.deepEqual(trapezoid.geospatial.points,[{easting:30.625,northing:30},{easting:75.625,northing:70}]);
save('S04-023-controls',{controls,rectangular,projected,trapezoid});
console.log('Viewport file',file);
await setup(async({open,send,query,tool})=>{
    assert.deepEqual(sample(file),src);
    const {path,id}=await open(file);
    const status=()=>send('document.status',{id});
    const report=[];
    async function verify(current,label,rotated){
        const before=await send('document.status',{id:current});
        const check=async points=>{
            const ask=(space,measurePath)=>query(current,'page',{page:3,measurePath,space});
            const user=await ask('user',points);
            const display=points.flatMap((v,i)=>i%2?[]:rotated?[2*(points[i+1]-40),2*(428-v)]:[2*(v-28),2*(points[i+1]-40)]);
            const page=await ask('page',display);
            assert.equal(user.rotation,rotated?90:0);
            assert.deepEqual(page.measurement,user.measurement);
            assert.deepEqual(user.measurements.map(x=>x.box),[xy,other]);
            return user.measurement;
        };
        const left=await check(location),right=await check(site),between=await check(cross);
        assert.deepEqual(left.geospatial.coordinateSystem,{type:'GEOGCS',epsg:4326});
        assert.deepEqual(left.geospatial.displayUnits,['M','SQM','DEG']);
        assert.deepEqual(left.geospatial.bounds,geo.Bounds);
        assert.equal(left.geospatial.unit,'deg');
        assert.deepEqual(left.geospatial.points.map(({latitude,longitude})=>[+latitude.toFixed(8),+longitude.toFixed(8)]),
            [[60.168,24.938],[60.170,24.942]]);
        assert.equal(left.calibrated,undefined);
        assert.equal(right.geospatial,undefined);
        assert.equal(right.calibrated.unit,'m');
        assert.deepEqual(right.coordinates.map(p=>[p.x.unit,p.y.unit]),[['m','cm'],['m','cm']]);
        assert.ok(Math.abs(right.calibrated.value-Math.hypot(2.4,1.6))<1e-8);
        assert.equal(right.paper.value,2*Math.hypot(48,80));
        assert.equal(between.reason,'no-single-viewport');
        assert.ok(!between.calibrated && !between.geospatial && between.paper.value===360);
        assert.equal((await send('document.status',{id:current})).revision,before.revision);
        report.push({label,rotated,left,right,between});
    }
    await verify(id,'original',false);
    await tool('document_edit',{id,revision:(await status()).revision,edit:{operation:'setPageGeometry',pageNumber:3,rotation:90}});
    await verify(id,'rotated',true);
    for(const direction of ['undo','redo']){
        await send('document.command',{id,direction});
        await verify(id,direction,direction==='redo');
    }
    assert.deepEqual(readFileSync(path),src);
    await send('document.save',{id});
    await send('document.discard',{id});
    const reopened=await send('document.open',{path,editor:true});
    assert.notEqual(id,reopened.id);
    await verify(reopened.id,'reopened',true);
    const output=readFileSync(path);
    assert.notEqual(sha(output),sha(src));
    writeFileSync(join(out,'S04-023-out.pdf'),output);
    const independent=JSON.parse(execFileSync(verifier,['-c',`import pikepdf,sys,json
with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:
 p=d.pages[2];a,b=p.VP
 assert p.Rotate==90 and p.UserUnit==2 and list(p.CropBox)==[28,40,428,540]
 assert list(a.BBox)==[48,100,208,340] and list(b.BBox)==[248,100,408,340]
 assert list(a.Measure.LPTS)==list(a.Measure.Bounds)==[0,0,0,1,1,1,1,0]
 assert a.Measure.GCS.EPSG==4326 and list(map(str,a.Measure.PDU))==['/M','/SQM','/DEG']
 assert str(b.Measure.X[0].U)=='m' and str(b.Measure.Y[0].U)=='cm'
 lat,lon,north,_,_,east,*_=map(float,a.Measure.GPTS)
 print(json.dumps([[round(lat+t*(north-lat),8),round(lon+t*(east-lon),8)] for t in [.25,.75]]))`,path]));
    assert.deepEqual(independent,[[60.168,24.938],[60.170,24.942]]);
    save('S04-023',{file,source:sha(src),saved:sha(output),report,independent});
    console.log('PASS',file,report.length);
});
