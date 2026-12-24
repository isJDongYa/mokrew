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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {owner,page,tool} from './check-pdf-core-metrics-desktop.mjs';

const file='pdf-viewport-dual-24f87baaad9a.pdf';
export const standardViewportFixtures=[file];

export async function checkPdfStandardViewportDesktop(ctx){
    const {activeDocument,project,openOffice,resize,host,valueOf,savedChecklistSamples,until,ui,evaluate,shot}=ctx;
    await resize(1550,965);
    await owner(ctx);
    const raw=readFileSync(join(project,file));
    await openOffice(file,page(1));
    const id=await activeDocument();
    const reader='.document-reading-controls:not([hidden]) ';
    await valueOf(reader+'input[type=number]','3');
    const status=()=>host.runtime.dispatch('document.status',{id});
    const before=await status();
    const measurements=[];
    for(const scale of [45,70]){
        await valueOf(reader+'input[data-zoom]',String(scale));
        const painted=await until(()=>evaluate('(()=>{const sheet='+ui(page(3))+';if(!sheet?.width)return;'+
            'const w=sheet.getBoundingClientRect().width;if(Math.abs(w-'+(800*scale/75)+')>1.1)return;'+
            'const color=(x,y)=>[...sheet.getContext("2d").getImageData(Math.floor(sheet.width*x/800),Math.floor(sheet.height*(1-y/1000)),1,1).data];'+
            'const a=color(120,240),b=color(480,240),gap=color(400,240);'+
            'if(a[2]>a[0]&&b[0]>b[2]&&gap[0]===gap[2])return {w,a,b,gap}})()'),'sample the two calibrated viewports');
        const read=async measurePath=>(await tool(ctx,'document_read',{id,pdf:{scope:'page',page:3,measurePath,space:'page'}})).content.measurement;
        const geo=await read([120,240,280,480]),grid=await read([480,240,576,400]),across=await read([120,240,480,240]);
        assert.deepEqual(geo.geospatial.points.map(p=>[+p.latitude.toFixed(6),+p.longitude.toFixed(6)]),[[60.168,24.938],[60.170,24.942]]);
        assert.ok(Math.abs(grid.calibrated.value-Math.hypot(2.4,1.6))<1e-8);
        assert.equal(grid.calibrated.unit,'m');
        assert.equal(across.reason,'no-single-viewport');
        assert.ok(!across.geospatial && !across.calibrated);
        measurements.push({scale,painted,geo,grid,across});
        await shot('S04-023-'+scale);
    }
    assert.deepEqual(measurements[0].geo,measurements[1].geo);
    assert.deepEqual(measurements[0].grid,measurements[1].grid);
    assert.equal((await status()).revision,before.revision);
    assert.deepEqual(raw,readFileSync(join(project,file)));
    writeFileSync(join(savedChecklistSamples,'S04-023-desktop.json'),JSON.stringify(measurements,null,2));
    console.log('PASS S04-023',measurements.map(m=>m.painted));
}
