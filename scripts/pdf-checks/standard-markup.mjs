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
import {testedFields} from './support/standard-field-cases.mjs';
import {witness} from './support/standard-sources.mjs';
import {verify} from './support/standard-verify.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {out, compile, engine, sha, save} from './support/runtime.mjs';
import {ref, obj, dict, open, name, store, strict, annotations} from './support/standard-session.mjs';

const {createPdfIncrementalUpdate:fixture}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {pdfAnnotationBorderWidth:width}=await engine('document/pdfAnnotationAppearanceResolver');
const cases=(await testedFields('markup')).map(trial=>({
  id:trial.id,file:trial.file,at:trial.at.container,key:trial.key,hash:trial.sample,output:trial.output,dir:trial.dir,
}));
assert.equal(cases.length,51);
for(const [num,key,owners] of [[695,'State',[42,44]],[335,'Vertices',[26]],[370,'Vertices',[21]]])
  for(const n of owners) cases.push({id:'PDF-S14-'+num,file:key==='State'?'F075':'F003',at:n+':0',key});

const noKeys=(values,change)=>Object.fromEntries(Object.entries({...values,...change}).filter(([,v])=>v!==undefined));
function summary(tree,at) {
  const item=annotations(tree).find(v=>v.ref===at);
  assert.ok(item,'missing annotation '+at);
  const {ref,subtype,pageNumber,invalidState,state,stateModel,replyType,inReplyToRef,missingRequiredEntries,
    callout,calloutEnding,iconName,caption,lineEndings,border,borderStyle,borderDash,borderEffect,vertices,path,
    invalidVertices,externalData}=item;
  const owner=tree.model.resolve({kind:'ref',objectNumber:Number(at.split(':')[0]),generationNumber:0});
  const paint={objects:tree.model.objects,version:tree.source.effectiveVersion};
  assert.equal(width(paint,owner),width(tree.model,owner));
  return {ref,subtype,pageNumber,invalidState,state,stateModel,replyType,inReplyToRef,missingRequiredEntries,
    callout,calloutEnding,iconName,caption,lineEndings,border,borderStyle,borderDash,borderEffect,vertices,path,
    invalidVertices,externalData,width:width(tree.model,owner)};
}

for(const {id,file,at,key,hash,output,dir} of cases) test(id+' '+file+' '+at+' /'+key,()=>{
  const n=Number(at.split(':')[0]),r=ref(n);
  const bytes=witness(file);
  const source=strict(bytes);
  const token=id+'-'+n;
  const entries=source.model.resolve(r).entries;
  assert.ok(entries[key]!=null && at.endsWith(':0'));
  const original=summary(source,at);
  if(hash) {
    assert.equal(sha(bytes),hash);
    const after=strict(readFileSync(join(dir,'files',output+'.pdf')));
    assert.deepEqual(summary(after,at),original);
  }
  const checks=[];
  function probe(label,patch,version,extension=false) {
    const objects=[obj(r,dict(noKeys(entries,patch)))];
    if(version) {
      const root=source.model.trailer.entries.Root;
      const Extensions=extension ? dict({ADBE:dict({BaseVersion:name('1.7'),ExtensionLevel:3})}) : undefined;
      objects.push(obj(root,dict(noKeys(source.model.catalog.entries,{Version:name(version),Extensions}))));
    }
    const raw=fixture(source.model,{objects});
    if(version) raw.write(version,5,'ascii');
    const data=store(token+'-'+label,raw);
    const tree=strict(data);
    assert.deepEqual(compile(tree),data);
    const view=summary(tree,at);
    if(version) assert.equal(tree.source.effectiveVersion,version);
    const changes=Object.fromEntries(Object.entries(patch).map(([k,v])=>[k,v??null]));
    checks.push({label,sha256:sha(data),changes,version:tree.source.effectiveVersion,extension,view});
    return view;
  }
  switch(key) {
    case 'RT': {
      assert.equal(original.replyType,entries.RT.value);
      assert.ok(original.inReplyToRef);
      const inactive=probe('unlinked',{IRT:undefined});
      assert.equal(inactive.replyType,undefined);
      assert.ok(inactive.missingRequiredEntries.includes('IRT'));
      assert.equal(probe('default',{RT:undefined}).replyType,'R');
      assert.equal(probe('group',{RT:name('Group')}).replyType,'Group');
      break;
    }
    case 'Border': {
      assert.deepEqual(original.border,entries.Border.slice(0,3));
      assert.equal(original.width,entries.Border[2]);
      for(const [label,BS,w] of [['style',dict({W:5}),5],['implicit',dict({}),1]]) {
        const active=probe(label,{BS});
        assert.equal(active.border,undefined);assert.equal(active.borderDash,undefined);
        assert.equal(active.width,w);assert.equal(active.borderStyle.width,w);
      }
      assert.equal(probe('unset',{Border:undefined}).width,1);
      if (['FreeText','Link'].includes(original.subtype)) {
        const limit=original.subtype==='FreeText'?['1.6','1.7']:['1.1','1.2'];
        const style={BS:dict({W:5})};
        assert.equal(probe('older',style,limit[0]).width,original.width);
        assert.equal(probe('active',style,limit[1]).width,5);
      }
      break;
    }
    case 'CL': case 'LE': {
      if(original.subtype==='FreeText') {
        assert.deepEqual(original.callout,entries.CL);assert.equal(original.calloutEnding,entries.LE.value);
        const plain=probe('plain',{IT:name('FreeText')});
        assert.ok(!plain.callout && !plain.calloutEnding);
        assert.equal(probe('missing',{CL:undefined}).calloutEnding,undefined);
        assert.equal(probe('implicit',{LE:undefined}).calloutEnding,'None');
      } else {
        assert.deepEqual(original.lineEndings,entries.LE.map(x=>x.value));
        assert.equal(probe('closed',{Subtype:name('Polygon')}).lineEndings,undefined);
      }
      break;
    }
    case 'BE':
      assert.equal(original.borderEffect.style,'C');
      assert.equal(probe('open',{Subtype:name('PolyLine')}).borderEffect,undefined);
      break;
    case 'CO': case 'CP':
      assert.deepEqual(original.caption,{position:'Top',offset:[0,4]});
      assert.equal(probe('off',{Cap:false}).caption,undefined);
      assert.deepEqual(probe('defaults',{CO:undefined,CP:undefined}).caption,{position:'Inline',offset:[0,0]});
      break;
    case 'Name':
      assert.equal(original.iconName,entries.Name.value);
      assert.equal(probe('legacy',{IT:name('StampImage')},'1.7').iconName,entries.Name.value);
      assert.equal(probe('other',{IT:name('StampImage')},'2.0').iconName,undefined);
      assert.equal(probe('standard',{IT:name('Stamp')},'2.0').iconName,entries.Name.value);
      assert.equal(probe('default',{Name:undefined,IT:undefined},'2.0').iconName,'Draft');
      break;
    case 'ExData': {
      const data=source.model.resolve(entries.ExData).entries;
      const kind=data.Subtype.value;
      assert.deepEqual(original.externalData,{subtype:kind,valid:true});
      assert.equal(probe('wrong-owner',{ExData:dict({...data,Type:name('Private')})}).externalData.reason,'type');
      assert.equal(probe('wrong-role',{ExData:dict({...data,Subtype:name('Private')})}).externalData.reason,'subtype');
      assert.equal(probe('legacy',{},'1.6').externalData.reason,'version');
      if (kind==='MarkupGeo') {
        assert.equal(probe('off',{},'1.7').externalData.reason,'extension');
        assert.equal(probe('on',{},'1.7',true).externalData.valid,true);
      } else {
        assert.equal(kind,'Markup3D');
        assert.equal(probe('base',{},'1.7').externalData.valid,true);
        assert.equal(probe('no-view',{ExData:dict(noKeys(data,{'3DV':undefined}))}).externalData.reason,'3DV');
        assert.equal(probe('no-model',{ExData:dict(noKeys(data,{'3DA':undefined}))}).externalData.reason,'3DA');
      }
      break;
    }
    case 'State': {
      assert.equal(original.state,entries.State);
      const review=original.stateModel==='Review';
      assert.equal(probe('missing',{State:undefined}).state,review?'None':'Unmarked');
      assert.equal(probe('unset',{State:undefined,StateModel:undefined}).state,undefined);
      for(const [label,State] of [['wrong-model',review?'Marked':'Accepted'],['unknown','Else'],['typed',true]]) {
        const bad=probe(label,{State});
        assert.equal(bad.invalidState,true);assert.equal(bad.state,undefined);
      }
      break;
    }
    case 'Vertices': {
      const Path=[[10,10],[100,20],[50,60]];
      assert.deepEqual(original.vertices,entries.Vertices);
      assert.ok(probe('absent',{Vertices:undefined}).missingRequiredEntries.includes('Vertices'));
      assert.ok(probe('incomplete',{Vertices:[0,1,2]}).invalidVertices);
      assert.ok(probe('type',{Vertices:false}).invalidVertices);
      assert.deepEqual(probe('legacy',{Path},'1.7').vertices,entries.Vertices);
      const alternate=probe('both',{Path},'2.0');
      assert.deepEqual(alternate.path,Path);assert.equal(alternate.vertices,undefined);
      const only=probe('path',{Path,Vertices:undefined},'2.0');
      assert.deepEqual(only.path,Path);
      assert.ok(!only.missingRequiredEntries?.includes('Vertices'));
      assert.ok(probe('neither',{Vertices:undefined},'2.0').missingRequiredEntries.includes('Vertices'));
      break;
    }
    default:assert.fail(key);
  }
  if (!hash) {
    const s=open(file+'.pdf',store(token+'-input',bytes));
    try {
      const title='Annotation state '+token;
      assert.ok(s.apply({operation:'setMetadata',values:{Title:title}}).changed);
      assert.deepEqual(summary(s.ast(),at),original);
      assert.ok(s.undo());assert.deepEqual(summary(s.ast(),at),original);
      assert.ok(s.redo());assert.deepEqual(summary(s.ast(),at),original);
      const output=store(token+'-output',s.serialize());
      s.close();
      const again=strict(output);
      assert.deepEqual(summary(again,at),original);
      assert.equal(again.model.resolve(again.model.trailer.entries.Info).entries.Title,title);
      assert.deepEqual(again.model.resolve(r).entries[key],entries[key]);
    } catch(error) {s.close();throw error;}
  }
  save(token,{id,at,file,key,original,checks,source:sha(bytes),output,history:!hash});
});
test.after(()=>verify('markup',out));
