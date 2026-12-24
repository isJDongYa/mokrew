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
import {witness} from './support/standard-sources.mjs';
import assert from 'node:assert/strict';
import {out, engine, save, sha, compile} from './support/runtime.mjs';
import {apply, ref, entries, dict, patch, obj, name, strict, store, annotations} from './support/standard-session.mjs';

const {readPdfMeasurementDefinition:definition,readPdfAnnotationMeasurement:measure}=await engine('document/pdfAnnotationMeasurement');
const trials=[];
for(const [file,n,key,index] of [['F183',7,'X',0],['F239',8,'D',1]]){
    const src=witness(file),ast=strict(src);
    const formats=entries(ast,n)[key],entry=formats[index];
    const unit=entries(ast,entry);
    const label=key==='X'?'horizontal':'distance';
    const inspect=(d,last)=>{
        const get=x=>x?.kind==='ref'?d.model.resolve(x):x;
        const view=definition(ref(n),get).units[label];
        const u=view[index];
        assert.deepEqual([u.fractionMode,u.precision,u.keepUnits],
            last?['D',unit.D,!!unit.FD]:['T',100,false]);
        assert.deepEqual(entries(d,entries(d,n)[key][index]),unit);
        return u;
    };
    const original=inspect(ast,true);
    const longer=[...formats,dict({U:'mm',C:10,D:10,FD:true})];
    const next=apply(ast,{objects:[patch(ast,n,{[key]:longer})]});
    const before=inspect(next,false);
    const changed=strict(store(file+'-longer',compile(next)));
    assert.deepEqual(inspect(changed,false),before);
    const restored=apply(changed,{objects:[patch(changed,n,{[key]:entries(changed,n)[key].slice(0,-1)})]});
    const final=strict(store(file+'-restored',compile(restored)));
    assert.deepEqual(inspect(final,true),original);
    trials.push({file,n,key,index,original,before,restored:inspect(final,true),source:sha(src)});
    if(file==='F183'){
        const invalid=patch(ast,n,{X:[dict({...unit,D:16})]});
        const rule={owner:ref(7),path:['X',0,'D'],alternatives:[{type:'integer',minimum:1,multipleOf:10}]};
        assert.throws(()=>apply(ast,{objects:[invalid]},[rule]),e=>e.code==='pdf-field.value');
        const raw=strict(store('invalid-decimal',compile(apply(ast,{objects:[invalid]}))));
        assert.equal(definition(raw.model.resolve(ref(7))).units.horizontal,undefined);
    }else {
        for(const [mode,denominator,keep,expected] of [
            ['D',undefined,true,'1 m 0.50 cm'],['D',undefined,false,'1 m 0.5 cm'],
            ['F',undefined,true,'1 m 8/16 cm'],['F',undefined,false,'1 m 1/2 cm'],
            ['F',8,true,'1 m 4/8 cm'],['R',undefined,false,'1 m 1 cm'],['T',undefined,false,'1 m 0 cm']]){
            const replacement={...unit,F:name(mode),FD:keep};
            if(denominator)replacement.D=denominator;else delete replacement.D;
            const edited=apply(ast,{objects:[obj(7,dict(replacement))]});
            const id='F239-'+mode+'-'+(denominator??'default')+'-'+keep;
            const saved=strict(store(id,compile(edited)));
            const get=x=>x?.kind==='ref'?saved.model.resolve(x):x;
            const active=definition(ref(n),get).units.distance[1];
            assert.equal(active.precision,denominator??(mode==='F'?16:100));
            const result=measure(ref(n),'Line',[0,0,20.1,0],get);
            assert.equal(result.formatted,expected);
            assert.equal(annotations(saved)[0].measurement.value,3.4);
            trials.push({id,mode,denominator,keep,expected,active,result});
        }
    }
}
save('unit-cases',trials);
console.log('verified selector and defaults',trials.length);

after(() => verify('units', out));
