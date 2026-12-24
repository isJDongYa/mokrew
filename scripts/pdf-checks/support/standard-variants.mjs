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
import {installed} from '../../document-check.mjs';
import {witness} from './standard-sources.mjs';
import assert from 'node:assert/strict';
import {parse, compile, save, sha} from './runtime.mjs';
import {apply, obj, dict, ref, store} from './standard-session.mjs';

const {createPdfIncrementalUpdate:fixture}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
export const source=id=>witness(id);
export const value=(a,n)=>a.model.resolve(typeof n==='number'?ref(n):n);
export const props=(a,n)=>{const v=value(a,n);return (v.dict??v).entries};
export function replace(a,n,path,replacement){
    function visit(v,i){
        if(i===path.length)return replacement;
        const key=path[i];
        if(Array.isArray(v)){
            const items=v.slice();
            if(i===path.length-1 && replacement===undefined)items.splice(key,1);
            else items[key]=visit(v[key],i+1);
            return items;
        }
        if(v.kind==='stream')return {...v,dict:visit(v.dict,i)};
        assert.equal(v.kind,'dict');
        const fields={...v.entries};
        if(i===path.length-1 && replacement===undefined)delete fields[key];
        else fields[key]=visit(fields[key],i+1);
        return dict(fields);
    }
    return obj(n,visit(value(a,n),0));
}
export const tree=(bytes,more={})=>parse(bytes,{repairPageTree:false,strictPageTree:true,strictSyntax:true,...more});
export const fields=(a,n,patch)=>dict(Object.fromEntries(Object.entries({...props(a,n),...patch}).filter(([,v])=>v!==undefined)));

// Capture the same owner and all edited objects for a second parser. Retain
// the source identity of indirect edges, not the expanded object graph.
function canonical(v){
    if(v?.kind==='ref')return {ref:[v.objectNumber,v.generationNumber]};
    if(v?.kind==='name')return {name:v.value};
    if(v?.kind==='dict')return {dict:Object.fromEntries(Object.entries(v.entries).filter(([,x])=>x!=null).map(([k,x])=>[k,canonical(x)]))};
    if(v?.kind==='stream')return {stream:canonical(v.dict),raw:sha(v.data)};
    if(typeof v==='string')return {hex:Buffer.from(v,'latin1').toString('hex')};
    return Array.isArray(v)?v.map(canonical):v;
}
export function variants(id,file,nodes,options={},inspect=()=>({})){
    const raw=typeof file==='string'?source(file):file,base=tree(raw,options);
    const key='S'+id;
    const cases=[];
    function capture(label,bytes,ast,objects,detail={}){
        const ids=[...new Set([...nodes,...objects.map(e=>e.ref.objectNumber)])];
        const record={label,sha:sha(bytes),owners:Object.fromEntries(ids.map(n=>[n,canonical(value(ast,n))])),
            version:ast.model.header.version,objects:ids.map(n=>{
                const node=ast.objectNodes.get(n+' 0');
                return {number:n,generation:0,source:node.source?.objectSpan??node.source?.valueSpan};
            }),...detail};
        store(key+'-'+label,bytes);
        cases.push(record);
        return record;
    }
    capture('original',raw,base,[],{detail:inspect(base)});
    function run(label,objects,error,assertions){
        if(error){
            const code=typeof error==='string'?{code:error}:error;
            assert.throws(()=>apply(base,{objects}),code,label+' editor');
            const bytes=fixture(base.model,{objects});
            assert.throws(()=>tree(bytes,options),code,label+' reopen');
            const imported=tree(bytes);
            assertions?.(imported);
            return capture(label,bytes,imported,objects,{rejected:code,editor:true,reopened:true});
        }
        const updated=apply(base,{objects});
        assert.ok(updated.revision>base.revision);
        const bytes=compile(updated),reopened=tree(bytes,options);
        const detail=inspect(reopened);
        assert.deepEqual(detail,inspect(updated),label);
        assert.notEqual(sha(bytes),sha(raw));
        assertions?.(reopened,detail);
        return capture(label,bytes,reopened,objects,{revision:updated.revision,detail});
    }
    function finish(){
        assert.ok(cases.some(c=>c.revision>0));
        if(typeof file==='string')assert.deepEqual(source(file),raw);
        save(key,{id:key,file:typeof file==='string'?file:sha(file),options,cases});
        console.log('PASS',key,cases.length);
    }
    return {base,run,finish};
}
