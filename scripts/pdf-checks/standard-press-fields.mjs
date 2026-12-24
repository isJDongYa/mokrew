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
import {deflateSync} from 'node:zlib';
import {out, engine} from './support/runtime.mjs';
import {obj, ref, dict, name} from './support/standard-session.mjs';
import {props, variants, value, replace} from './support/standard-variants.mjs';

const {inspectPdfPrintResource:inspect}=await engine('document/pdfPrintResourceFields');
const {resolvePdfImageColorSpace:color}=await engine('color/pdfColorspaces');
const {createPdfImageEncodingContext:context}=await engine('content/pdfStreamContexts');
const screen=n=>({kind:'screen',owner:ref(n)});
const type2=dict({FunctionType:2,Domain:[0,1],C0:[0],C1:[1],N:1.1});
function group(code,file,nodes,spec){
    return variants(code,file,nodes,{printChecks:[spec]},ast=>{
        const detail=inspect(ast.model,spec);
        assert.deepEqual(detail.issues,[]);
        return detail;
    });
}
for(const [family,key,defaults,start] of [['Cal','Gamma',[1,1,1],152],['LabA','Range',[-100,100,-100,100],210]]){
    const parent=['Resources','ColorSpace',family,1,key],count=defaults.length;
    for(let i=0;i<count;i++){
        const rule={owner:ref(3),path:parent,required:false,alternatives:[{type:'array',itemCounts:[count]}],defaultValue:defaults};
        const {base,run,finish}=variants('21-'+(start+i),'F234',[3],{fieldRules:[rule],strictFields:true},a=>{
            const raw=props(a,3).Resources.entries.ColorSpace.entries[family];
            const c=color(context(a.model.objects).colorContext,raw);
            return c[key.toLowerCase()];
        });
        const tuple=props(base,3).Resources.entries.ColorSpace.entries[family][1].entries[key];
        const set=v=>replace(base,3,parent,v);
        const updated=tuple.slice();
        updated[i]=key==='Gamma'?1.4+i/10:tuple[i]+1;
        const indirect=updated.slice();
        indirect[i]=ref(51);
        run('changed',[set(updated)],null,(_,v)=>assert.deepEqual(v,updated));
        run('reference',[set(indirect),obj(51,updated[i])],null,(_,v)=>assert.deepEqual(v,updated));
        run('default',[set(undefined)],null,(_,v)=>assert.deepEqual(v,defaults));
        run('short',[set(tuple.filter((_,n)=>n!==i))],'pdf-field.value');
        finish();
    }
}
{
    const {base,run,finish}=group('19-119','F088',[5],{kind:'opi',owner:ref(5)});
    const set=v=>replace(base,5,['OPI','1.3','Color'],v);
    assert.deepEqual(inspect(base.model,{kind:'opi',owner:ref(5)}).detail.color,[0,0,0,1,'Black']);
    const ink=[.02,.5,.3,0,'Rose'];
    run('named',[set(ink)],null,(_,v)=>assert.deepEqual(v.detail.color,ink));
    run('short',[set(ink.slice(0,4))],'pdf-print.tuple');
    run('wrong',[set([...ink.slice(0,4),name('Rose')])],'pdf-print.tuple');
    run('excess',[set([1.2,0,0,0,'Red'])],'pdf-print.tuple');
    finish();
}
{
    const {base,run,finish}=group('18-137','F089',[6],{kind:'opi',owner:ref(6)});
    const path=['OPI','2.0'];
    const set=v=>replace(base,6,[...path,'Size'],v);
    const {Size,CropRect,...rest}=props(base,6).OPI.entries['2.0'].entries;
    run('larger',[set([480,320])],null,(_,v)=>assert.deepEqual(v.detail.size,[480,320]));
    run('omit',[replace(base,6,path,dict(rest))],null,(_,v)=>assert.equal(v.detail.size,undefined));
    run('orphan',[set(undefined)],'pdf-print.missing-required');
    run('crop',[replace(base,6,[...path,'CropRect'],undefined)],'pdf-print.missing-required');
    for(const [l,x] of [['width',[0,4]],['height',[4,-1]],['length',[1]],['type',name('Image')]])
        run(l,[set(x)],'pdf-print.dimensions');
    run('legacy',[replace(base,1,['Version'],name('2.0'))],null,(_,v)=>assert.equal(v.version,2));
    finish();
}
for(const [id,key,required,optional] of [['013','Colorants','LagoonOrange','Cyan'],['015','Process','Cyan','LagoonOrange']]){
    const path=['Resources','ColorSpace','Press'];
    const {base,run,finish}=group('13-'+id,'F076',[4,5,6],{owner:ref(4),kind:'inks',path});
    const press=props(base,4).Resources.entries.ColorSpace.entries.Press;
    const { [key]:field,...rest }=press[4].entries;
    const set=(inks,props)=>replace(base,4,path,[press[0],inks.map(name),press[2],press[3],dict(props)]);
    const both=['Cyan','LagoonOrange'];
    run('reference',[set(both,{...rest,[key]:ref(12)}),obj(12,field)]);
    run('absent',[set(both,rest)],'pdf-print.missing-required');
    run('wrong',[set(both,{...rest,[key]:false})],'pdf-print.type');
    run('standard',[set(both,{...rest,Subtype:name('DeviceN')})]);
    // Keep the two-input tint transform and the number of paint operands.
    const simple=(ink,record)=>[set(ink==='Cyan'?['Cyan','Magenta']:['LagoonOrange','None'],record)];
    run('no-'+key,simple(optional,rest));
    run('only-'+key,simple(required,rest),'pdf-print.missing-required');
    if(key==='Colorants')run('mismatch',[set(both,{...rest,Colorants:dict({})})],'pdf-print.separation');
    else run('version',[replace(base,1,['Version'],name('2.0'))]);
    finish();
}

const fn=Buffer.from('{ dup mul }','latin1');
const functionStream={kind:'stream',data:fn,dict:dict({FunctionType:4,Domain:[0,1],Range:[0,1],Length:fn.length})};
for(const [id,file,parent,child,individual] of [['093','F119',15,17,17],['104','F081',24,22,12],['119','F081',24,23,15]]){
    const checks=[screen(parent),screen(individual)];
    const {base,run,finish}=variants('13-'+id,file,[parent,child,individual],{printChecks:checks},a=>checks.map(c=>inspect(a.model,c).detail));
    const set=v=>replace(base,child,['TransferFunction'],v);
    run('dictionary',[set(type2)]);
    run('function',[set(ref(60)),obj(60,functionStream)]);
    run('required',[set(undefined)],'pdf-print.missing-required');
    run('string',[set('Identity')],'pdf-print.function');
    run('unknown',[set(name('Default'))],'pdf-print.function');
    run('wrong-object',[set(ref(1))],'pdf-print.function');
    if(individual!==child){
        run('optional',[replace(base,individual,['TransferFunction'],name('Identity'))]);
        assert.equal(props(base,individual).TransferFunction,undefined);
    }else{
        // A stand-alone screen no longer belongs to the Type 5 parent.
        const isolated=value(base,child);
        const {TransferFunction,...screenValues}=isolated.entries;
        const second=variants('13-093-alone',file,[12,17],{printChecks:[{owner:ref(12),kind:'screen',path:['HT']}]},
            a=>inspect(a.model,{kind:'screen',owner:ref(12),path:['HT']}).detail);
        second.run('no-parent',[replace(base,12,['HT'],dict(screenValues))]);
        second.finish();
    }
    finish();
}
{
    const {base,run,finish}=group('13-108','F081',[15,18],screen(15));
    const single=v=>replace(base,15,['DL'],v);
    run('absent',[single(undefined)]);
    run('wrong',[single(4)],'pdf-print.dimensions');
    run('type',[single('8')],'pdf-print.dimensions');
    const second=variants('13-108-pair','F081',[18],{printChecks:[screen(18)]},a=>inspect(a.model,screen(18)).detail);
    const pair=v=>replace(base,18,['DL'],v);
    second.run('both',[pair(16)],null,(_,v)=>assert.equal(v[0].bytes,16));
    second.run('one-byte-second',[pair(12)],'pdf-print.dimensions');
    second.run('payload',[obj(18,{...value(base,18),data:deflateSync(Buffer.alloc(12)),
        dict:dict({...props(base,18),Length:deflateSync(Buffer.alloc(12)).length,DL:16})})],'pdf-print.threshold-data');
    second.finish();
    finish();
}
{
    const {base,run,finish}=group('13-117','F081',[18],screen(18));
    const set=v=>replace(base,18,['Height2'],v);
    run('single',[obj(18,value(base,15))]);
    run('reshape',[obj(18,{...value(base,18),dict:dict({...props(base,18),Height2:1,Width2:4})})]);
    run('absent',[set(undefined)],'pdf-print.missing-required');
    run('unpaired',[replace(base,18,['Width2'],undefined)],'pdf-print.missing-required');
    for(const [key,h] of [['zero',0],['negative',-1],['fraction',.5],['string','2']])
        run(key,[set(h)],'pdf-print.dimensions');
    finish();
}
{
    const {base,run,finish}=group('13-123','F081',[24,21,22,23],{...screen(24),colorants:['Varnish']});
    const set=(k,v)=>replace(base,24,[k],v);
    run('absent',[set('Cyan',undefined)]);
    run('custom',[set('Varnish',ref(23))]);
    run('dictionary',[set('Cyan',dict({HalftoneType:1,Frequency:80,Angle:60,SpotFunction:name('Round'),TransferFunction:name('Identity')}))]);
    run('type6',[set('Cyan',ref(21))]);
    run('not-ink',[set('Unregistered',ref(22))],'pdf-print.unknown-ink');
    run('wrong',[set('Cyan',name('Identity'))],'pdf-print.type');
    run('recursive',[set('Cyan',ref(24))],'pdf-print.type');
    finish();
}
{
    const {base,run,finish}=group('13-297','F184',[25,22],{kind:'mask',owner:ref(25),path:['SMask']});
    const set=v=>replace(base,22,['Group','CS'],v);
    run('explicit',[set(name('DeviceGray'))]);
    run('missing',[replace(base,25,['SMask','G'],undefined)],'pdf-print.missing-required');
    run('type',[replace(base,25,['SMask','G'],ref(1))],'pdf-print.type');
    run('group',[replace(base,22,['Group','S'],name('Opaque'))],'pdf-print.group');
    run('space',[set(undefined)],'pdf-print.blending-space');
    run('alpha',[replace(base,25,['SMask','S'],name('Alpha')),set(undefined)]);
    finish();
}

after(() => verify('variants', out));
