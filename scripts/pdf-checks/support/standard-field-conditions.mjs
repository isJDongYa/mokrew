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
import {parseArlingtonCondition} from './arlington-predicates.mjs';

// Only translate explicit, local conditions. Unknown contextual predicates
// require a separate witness, never a constant "optional" rule.
function condition(node) {
  if (!node) throw Error('unparsed condition');
  if (node.call==='IsRequired') return condition(node.args[0]);
  if (node.call==='Not') return {not:condition(node.args[0])};
  if (node.call==='NotStandard14Font') return {standardFont:false};
  if (node.call==='IsPDFTagged') return {tagged:true};
  const test={IsPDFVersion:'exact',BeforeVersion:'before',SinceVersion:'since'}[node.call];
  if (test) {
    const version={version:test,number:node.args[0].literal};
    assert.ok(Number.isFinite(version.number));
    return node.args.length===1?version:{all:[version,condition(node.args[1])]};
  }
  if (node.call==='IsPresent' && /^[a-z0-9_]+$/iu.test(node.args[0]?.name??'')) return {key:node.args[0].name};
  if (node.op==='&&'||node.op==='||') return {[node.op==='&&'?'all':'any']:[condition(node.left),condition(node.right)]};
  if (['>=','<='].includes(node.op) && /^@\w+$/u.test(node.left?.name??'') && Number.isFinite(node.right.literal))
    return {key:node.left.name.slice(1),compare:node.op==='>='?'ge':'le',value:node.right.literal};
  if (node.op==='==' && /^@[a-z0-9_]+$/iu.test(node.left?.name??'')) {
    const equals=node.right.literal??node.right.name;
    assert.ok(equals!==undefined && !String(equals).startsWith('@'));
    return {key:node.left.name.slice(1),equals};
  }
  throw Error('condition needs a contextual witness');
}

export function dependencyRules(schema,row) {
  const requiredWhen=row.required.startsWith('fn:IsRequired')?condition(parseArlingtonCondition(row.required)):undefined;
  const font=/^Font(?:TrueType|Type1|MultipleMaster)$/u.test(schema);
  const excludes=/^\[fn:(?:Eval\(fn:)?Not\(fn:IsPresent\(\w+\)(?: \|\| fn:IsPresent\(\w+\))*\)\)?\]$/u.test(row.special)
    ? [...row.special.matchAll(/fn:IsPresent\((\w+)\)/gu)].map(x=>x[1]):undefined;
  if (!requiredWhen && !excludes) throw Error('no local trigger');
  return {requiredWhen,excludes,
    ...(schema==='OptContentZoom'?{bounds:row.key==='min'?{atMost:'max'}:{atLeast:'min'}}:{}),
    ...(schema==='OPIVersion20Dict' && row.key==='Size'?{positiveDimensions:true}:{}),...(font && row.key==='Widths'?{simpleFontWidths:true}:{}),
    ...(row.indirect==='fn:MustBeIndirect(fn:BeforeVersion(2.0))'?{indirectBefore:2}:{})};
}

const name=value=>({kind:'name',value});
const change=(key,value)=>({changes:{[key]:value}});
const modelPage=ast=>{
  for (const [id,n] of ast.objectNodes) if (n.value?.entries?.Type?.value==='Page') {
    const [objectNumber,generationNumber]=id.split(' ').map(Number);
    return {kind:'ref',objectNumber,generationNumber};
  }
  throw Error('missing page target');
};
const base14={version:1.7,changes:{Subtype:name('Type1'),BaseFont:name('Courier')}};
const versionNumbers={'fn:IsRequired(fn:BeforeVersion(1.3))':[1.2,1.3],
  'fn:IsRequired(fn:IsPDFVersion(1.0))':[1,1.1],'fn:IsRequired(fn:IsPDFVersion(1.5))':[1.5,1.6]};
function toggle(schema,key,expression,parent,model) {
  if (schema==='ActionLaunch') return [{changes:{Mac:null,Unix:null,Win:null}},
    {changes:{Mac:null,Unix:null,Win:{kind:'dict',entries:{F:'sample.pdf'}}}}];
  if (schema==='ActionGoToE' && key==='T') return [change('F',null),change('F','read-only.pdf')];
  if (schema==='ActionRendition' && key==='AN') return [change('OP',0),change('OP',null)];
  if (schema==='FileSpecification' && key==='EF') return [change('RF',{kind:'dict',entries:{}}),change('RF',null)];
  if (schema==='TargetEmbedded' && key==='N')
    return [{changes:{A:null,P:null,R:name('C')}},{changes:{A:0,P:0,R:name('C')}}];
  if (schema==='AnnotTrapNetwork') {
    if (key==='LastModified') return [{changes:{Version:null,AnnotStates:null}},{changes:{Version:[],AnnotStates:[]}}];
    return [{version:1.3},{version:1.4,changes:{LastModified:'D:20261218120000Z'}}];
  }
  if (versionNumbers[expression]) return versionNumbers[expression].map(version=>({version}));
  if (expression.includes('fn:NotStandard14Font()')) return [{version:2},base14];
  if (expression.includes('fn:IsPDFTagged()')) return [{tagged:true},{tagged:false}];
  if (expression.includes('fn:IsPDFVersion(1.5)')) return [{version:1.5},{version:1.6}];
  const helper=expression.match(/^fn:IsRequired\(fn:IsPresent\((\w+)\)\)$/u)?.[1];
  if (helper && parent[helper]) return [change(helper,parent[helper]),change(helper,null)];
  if (helper==='LLE') return [change('LLE',1),change('LLE',null)];
  if (helper==='PieceInfo') return [change('PieceInfo',{kind:'dict',entries:{}}),change('PieceInfo',null)];
  const use=expression.match(/^fn:IsRequired\(fn:Not\(fn:IsPresent\((\w+)\)\)\)$/u)?.[1];
  if (use) {
    const substitute={max:32,min:0,WKT:'GEOGCS["WGS 84"]',EPSG:4326,UF:parent.F,F:parent.UF};
    const value=parent[use]??substitute[use];
    if (value!=null) return [change(use,null),change(use,value)];
  }
  if (/^A?F(?:ile|File)Specification$/u.test(schema) && key==='F')
    return [{changes:{DOS:null,Mac:null,Unix:null}},{changes:{DOS:parent.F,Mac:null,Unix:null}}];
  if (key==='Type' && parent.EF && schema==='FileSpecification')
    return [change('EF',parent.EF),{changes:{EF:null,EP:null,RF:null}}];
  const en={GTS_Scope:['Stream','File'],Action:['Include','All'],View:['C','D'],O:[key==='NS'?'NSO':'UserProperties','Layout'],
    S:['T','F'],MS:[key==='C2W'?'M':'U3D',key==='C2W'?'U3D':'M'],Subtype:['P','O'],
    AFRelationship:['EncryptedPayload','Data'],MACLocation:[key==='SigObjRef'?'AttachedToSig':'Standalone',key==='SigObjRef'?'Standalone':'AttachedToSig']};
  for (const [field,values] of Object.entries(en)) {
    if (expression.includes('@'+field+'==')) return values.map(v=>change(field,name(v)));
  }
  if (key==='R' && schema==='ActionRendition') return [change('OP',0),change('OP',1)];
  if (['Target','TargetEmbedded'].includes(schema)&&key!=='N') {
    const peer=key==='P'?'A':'P';
    if (model.resolve(parent.R)?.value==='C' && parent[peer]!=null)
      return [change(peer,parent[peer]),change(peer,null)];
  }
  if (schema==='3DUnits') {
    const options=[key[0]+'Sm',key[0]+'Sn'];
    const active=options.find(k=>parent[k]!=null);
    if(active) return [change(active,parent[active]),{changes:Object.fromEntries(options.map(k=>[k,null]))}];
  }
  throw Error('no complete set of trigger states yet: '+expression);
}

export function verifyDependency({ast,item,group,edit,entries,disk,parse,forge,apply,read,compile,label,describe}) {
  const {rule,row,key,target:{schema}}=item;
  const {owner,node,path}=group;
  const parent=path.reduce((n,k)=>entries(n)[k],node.value);
  const properties=entries(parent),root=ast.model.trailer.entries.Root;
  const options={repairPageTree:false,strictPageTree:true,strictSyntax:true,fieldRules:[rule]};
  const current=read(ast,rule);
  const controls={active:current.triggered,variants:[]};
  const dictionary=(state,missing)=>{
    const changes=state.changes??{};
    const objects=[{ref:owner,value:edit(node.value,path,e=>{
      for (const [k,v] of Object.entries(changes)) {
        if (v===null) delete e[k]; else e[k]=v;
      }
      if (missing) delete e[key];
    })}];
    if (state.tagged!==undefined || state.version && ast.model.catalog.entries.Version) {
      assert.notEqual(label(root),label(owner));
      const value=edit(ast.model.catalog,[],e=>{
        if (state.tagged!==undefined) e.MarkInfo={kind:'dict',entries:{Marked:state.tagged}};
        if (state.version) delete e.Version;
      });
      objects.push({ref:root,value});
    }
    return {objects};
  };
  const store=(state,missing)=>{
    const input=forge(ast.model,dictionary(state,missing));
    if (state.version) {
      assert.equal(input.toString('ascii',0,5),'%PDF-');
      input.write(state.version.toFixed(1),5,'ascii');
    }
    const {hash,saved}=disk(input);
    const tree=parse(saved,options);
    assert.deepEqual(tree.source.crossReferenceRepairs,[]);
    assert.deepEqual(tree.pageTreeRepairs,[]);
    return {hash,saved,tree,result:read(tree,rule)};
  };
  const refuse=(state,code,missing=false)=>{
    const probe=store(state,missing);
    assert.equal(probe.result.diagnostic?.code,code);
    assert.ok(probe.tree.diagnostics.some(x=>x.code===code));
    assert.throws(()=>parse(probe.saved,{...options,strictFields:true}),{code});
    assert.throws(()=>apply(probe.tree,{objects:[]},[rule]),{code});
    controls.variants.push({sha256:probe.hash,state,code});
  };
  if (rule.requiredWhen) {
    const states=toggle(schema,key,row.required,properties,ast.model);
    const check=item.checks.find(c=>c.column==='required');
    assert.equal(check.result,current.triggered?'pass':'not-applicable');
    for (const [index,state] of states.entries()) {
      const required=index===0;
      const available=store(state,false);
      const original=available.result;
      assert.equal(original.triggered,required,JSON.stringify(original.diagnostic));
      assert.deepEqual(original.value,current.value);
      assert.equal(original.version,state.version??current.version);
      controls.variants.push({sha256:available.hash,state,required,version:original.version});
      const without={objects:[{ref:owner,value:edit(available.tree.objectNodes.get(label(owner)).value,path,e=>{delete e[key]})}]};
      if (required) {
        assert.throws(()=>apply(available.tree,without,[rule]),{code:'pdf-field.missing-required'});
        refuse(state,'pdf-field.missing-required',true);
      } else {
        const draft=apply(available.tree,without,[rule]);
        const {saved,hash}=disk(compile(draft));
        const reopened=parse(saved,{...options,strictFields:true});
        assert.deepEqual(reopened.source.crossReferenceRepairs,[]);
        const result=read(reopened,rule);
        assert.equal(result.origin,Object.hasOwn(rule,'defaultValue')?'default':'absent');
        if (result.origin==='default') assert.deepEqual(result.value,rule.defaultValue);
        controls.variants.push({sha256:hash,state,required,version:result.version,origin:result.origin,fallback:result.value});
      }
    }
  }
  if (rule.indirectBefore) {
    const value=ast.model.resolve(properties[key]);
    const direct=change(key,value);
    refuse({...direct,version:1.7},'pdf-field.reference-form');
    const at2=store({...direct,version:2},false);
    assert.equal(at2.result.indirect,false);
    assert.deepEqual(at2.result.value,current.value);
    controls.variants.push({sha256:at2.hash,state:{...direct,version:2},direct:true});
  }
  for (const peer of rule.excludes??[]) {
    const other=peer==='EPSG'?4326:peer==='WKT'?'GEOGCS["WGS 84"]':
      peer==='Dest'?[modelPage(ast),name('Fit')]:properties[key];
    assert.notEqual(other,undefined);
    refuse({...change(peer,other),peer},'pdf-field.mutually-exclusive');
  }
  if (rule.positiveDimensions) {
    for (const pair of [[0,1],[1,-1]]) refuse(change(key,pair),'pdf-field.dimensions');
  }
  if (rule.bounds) refuse({changes:{min:8,max:4}},'pdf-field.bounds');
  if (rule.simpleFontWidths) {
    const first=ast.model.resolve(properties.FirstChar),last=ast.model.resolve(properties.LastChar);
    assert.equal(current.value.length,last-first+1);
    assert.ok(current.value.length);
    controls.widths={first,last,count:current.value.length,hash:describe(current.value).sha256};
    refuse(change('Widths',current.value.slice(1)),'pdf-field.width-count');
  }
  return controls;
}
