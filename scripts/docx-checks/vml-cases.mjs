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
import { installed } from '../document-check.mjs';
// Checklist IDs follow top-level declaration order in the two VML schemas.
// Keep both namespace and declaration kind: fill is both a VML and Office
// element, and an attribute name alone is not a type declaration.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {unzipSync,strFromU8} from 'fflate';
const { parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
import {sha} from '../docx-edition-inputs.mjs';

const ns={
  v:'urn:schemas-microsoft-com:vml',o:'urn:schemas-microsoft-com:office:office',
  w10:'urn:schemas-microsoft-com:office:word',x:'urn:schemas-microsoft-com:office:excel',
  pvml:'urn:schemas-microsoft-com:office:powerpoint',m:'http://schemas.openxmlformats.org/officeDocument/2006/math',
  xsi:'http://www.w3.org/2001/XMLSchema-instance',probe:'urn:example',
};
export const scope=Object.entries(ns).map(([k,v])=>' xmlns:'+k+'="'+v+'"').join('');
const filename={v:'vml-main.xsd',o:'vml-officeDrawing.xsd'};
export function schemas(base){
  const catalog={};
  for(const family of ['Strict','Transitional']){
    const bytes=readFileSync(base+'/OfficeOpenXML-XMLSchema-'+family+'.zip');
    const files=unzipSync(bytes);
    const schemas={};
    for(const [prefix,name] of Object.entries(filename)){
      assert.equal(!!files[name],family==='Transitional');
      if(files[name])schemas[prefix]=strFromU8(files[name]).replaceAll('\r','');
    }
    catalog[family]={schemas,sha:sha(bytes)};
  }
  return catalog;
}
const make=(tag,attrs={},contents='')=>'<'+tag+Object.entries(attrs).map(([k,v])=>' '+k+'="'+v+'"').join('')+
  (contents?'>'+contents+'</'+tag+'>':'/>');
const field=(tag,child)=>make(tag,{},child);
const qualify=(prefix,name)=>name.includes(':')?name:prefix+':'+name;
const elementName=(prefix,el)=>qualify(prefix,el.ref??el.name);
const attrName=(prefix,el)=>el.ref?qualify(prefix,el.ref):el.form==='qualified'?qualify(prefix,el.name):el.name;
const short=node=>({
  kind:node.name.localName,...Object.fromEntries(node.attributes.map(a=>[a.name.qualifiedName,a.value])),
  kids:node.children.filter(c=>c.kind==='element').map(short),
});
const required={'o:r':{id:'rule'},'o:clippath':{'o:v':'m0,0l12,12e'},'x:ClientData':{ObjectType:'Note'}};
const content=tag=>tag==='o:equationxml'?'<m:oMath/>':tag==='o:LockedField'?'false':
  ['o:LinkType','o:FieldCodes'].includes(tag)?'Example':'';
const sample=tag=>make(tag,required[tag],content(tag));
const group={
  'v:formulas':['v:f'],'v:handles':['v:h'],'o:shapelayout':['o:idmap','o:regrouptable','o:rules'],
  'o:regrouptable':['o:entry'],'o:rules':['o:r'],'o:r':['o:proxy'],'o:diagram':['o:relationtable'],
  'o:relationtable':['o:rel'],'o:shapedefaults':['o:colormru','o:colormenu'],
  'v:shapetype':['o:complex'],'v:stroke':['o:left','o:top','o:right','o:bottom','o:column'],
  'v:fill':['o:fill'],'v:group':['o:diagram'],'o:OLEObject':['o:LinkType','o:FieldCodes','o:LockedField'],
  'v:shape':['v:fill','v:formulas','v:handles','v:imagedata','v:path','v:textbox','v:shadow','v:stroke','v:textpath',
    'o:skew','o:extrusion','o:callout','o:lock','o:clippath','o:signatureline','o:ink','o:equationxml'],
};
const parent=Object.fromEntries(Object.entries(group).flatMap(([p,kids])=>kids.map(tag=>[tag,p])));
const outer=tag=>tag==='o:OLEObject'||tag==='o:shapedefaults'||tag==='o:shapelayout'?'w:object':'w:pict';
const host=(name,xml)=>{
  let level=name,fragment=xml;
  while(parent[level]){
    level=parent[level];
    fragment=make(level,required[level],fragment);
  }
  return field('w:p',field('w:r',field(outer(level),fragment)));
};
const defaults={
  style:'position:absolute;width:48pt;height:32pt',coordsize:'21600,21600',coordorigin:'0,0',
  fillcolor:'#123456',strokecolor:'#456789',strokeweight:'2pt',opacity:'50%',weight:'1.5pt',gap:'3pt',
  inset:'2pt,3pt,4pt,5pt',eqn:'sum 0 1 2',points:'0,0 15,12 24,36',from:'0,0',to:'18,24',
  control1:'1,2',control2:'3,4',path:'m0,0l12,12e',v:'m0,0l12,12e',data:'1',id:'unique',
  'o:v':'m0,0l12,12e','o:title':'Title','o:relid':'mixed','r:id':'mixed',
};
const basic={'s:ST_ColorType':'#2468AC','s:ST_TrueFalse':'t','s:ST_TrueFalseBlank':'false',
  's:ST_Guid':'{00000000-0000-0000-0000-000000000001}','xsd:float':'1.25','xsd:decimal':'3.25',
  'xsd:int':'1','xsd:integer':'2','xsd:base64Binary':'AQID','r:ST_RelationshipId':'mixed'};
const bad={'s:ST_TrueFalse':'y','s:ST_TrueFalseBlank':'no','s:ST_Guid':'INVALID','xsd:float':'p',
  'xsd:decimal':'1.3x','xsd:int':'2147483648','xsd:integer':'1.2','xsd:base64Binary':'AB=='};

export function vmlCases(source){
  const map=new Map(),rows=[];
  for(const [key,text] of Object.entries(source)){
    const root=short(parseOoxmlXml(text,filename[key]).children.find(e=>e.kind==='element'));
    const entries=root.kids.filter(e=>e.name);
    assert.equal(entries.length,key==='v'?73:120);
    for(const [i,e] of entries.entries()){
      e.id=(key==='v'?'VM-':'VO-')+String(i+1).padStart(3,'0');
      e.prefix=key;e.q=qualify(key,e.name);
      map.set(e.kind+' '+e.q,e);
    }
  }
  const get=(what,key)=>map.get(what+' '+key);
  const decls=[...map.values()];
  const enums=new Map();
  for(const e of decls.filter(e=>e.kind==='simpleType')){
    enums.set(e.q,e.kids[0].kids.filter(item=>item.kind==='enumeration').map(item=>item.value));
  }
  const hosts=new Map();
  for(const e of decls.filter(e=>e.kind==='element')){
    const q=qualify(e.prefix,e.type);
    if(!hosts.has(q))hosts.set(q,[]);
    hosts.get(q).push(e.q);
  }
  for(const parent of decls.filter(e=>e.kind==='complexType')){
    for(const model of parent.kids.filter(c=>['sequence','all'].includes(c.kind))){
      for(const e of model.kids.filter(c=>c.type?.startsWith('CT_')))hosts.set(qualify(parent.prefix,e.type),[elementName(parent.prefix,e)]);
    }
  }
  const types=decls.filter(e=>e.kind==='complexType');
  const fields=def=>def.kids.flatMap(a=>{
    const key=def.prefix;
    if(a.kind==='attributeGroup')return fields(get('attributeGroup',qualify(key,a.ref)));
    if(a.kind!=='attribute')return [];
    const name=attrName(key,a),source=a.ref?get('attribute',name):null;
    const type=source?qualify(source.prefix,source.type):a.ref?'r:ST_RelationshipId':qualify(key,a.type);
    const choices=enums.get(type);
    const value=name==='r:href'&&key==='v'?'link':name.startsWith('r:')&&key==='v'?'photo':choices?.[0]??basic[type]??defaults[name]??'mixed';
    return [{name,source,type,required:a.use==='required',value,invalid:choices?.length?'unknown':bad[type],initial:a.default??source?.default}];
  });
  const add=(id,label,tag,fragment,valid=true,application=valid)=>{
    assert.ok(id&&label&&tag&&fragment);
    rows.push({id,label,tag,fragment,valid,application});
  };
  const locations=new Map();
  for(const def of types){
    const tags=hosts.get(def.q);
    assert.ok(tags,def.q);
    for(const tag of tags){
      for(const a of fields(def)){
        const placed={tag,a,nested:false};
        const remember=k=>{if(!locations.has(k))locations.set(k,[]);locations.get(k).push(placed)};
        if(a.source)remember(a.source.id);
        if(enums.has(a.type))remember(a.type);
      }
    }
  }
  const groups={
    AG_Id:'v:shape',AG_Style:'v:shape',AG_Type:'v:shape',AG_Adj:'v:shape',AG_Path:'v:shape',
    AG_Fill:'v:shape',AG_Chromakey:'v:shape',AG_Ext:'o:lock',AG_CoreAttributes:'v:shape',
    AG_ShapeAttributes:'v:shape',AG_OfficeCoreAttributes:'v:shape',AG_OfficeShapeAttributes:'v:shape',
    AG_AllCoreAttributes:'v:shape',AG_AllShapeAttributes:'v:shape',AG_ImageAttributes:'v:imagedata',AG_StrokeAttributes:'v:stroke',
  };
  const xml=(tag,data={},inner=content(tag))=>host(tag,make(tag,data,inner));
  const shapeGroup=get('group','v:EG_ShapeElements');
  const shapeItems=shapeGroup.kids[0].kids.map(c=>elementName('v',c));
  assert.equal(shapeItems.length,23);
  const branches=(id,tag)=>{
    for(const child of shapeItems){
      add(id,'branch '+child,tag,xml(tag,{},sample(child)));
      add(id,'repeat '+child,tag,xml(tag,{},sample(child).repeat(2)));
    }
    add(id,'all shape items',tag,xml(tag,{},shapeItems.map(sample).join('')));
    add(id,'foreign item',tag,xml(tag,{},'<probe:unknown/>'),false);
  };
  branches(shapeGroup.id,'v:shape');
  const attribute=(def,tag,fieldList)=>{
    const id=def.id;
    const mandatory=Object.fromEntries(fieldList.filter(f=>f.required).map(f=>[f.name,f.value]));
    const all=Object.fromEntries(fieldList.map(f=>[f.name,f.value]));
    const go=(label,data,ok=true,app=ok)=>add(id,label,tag,xml(tag,data),ok,app);
    go('omitted apart from required',mandatory);
    if(fieldList.length)go('all attributes',all);
    go('undeclared attribute',{...mandatory,unlisted:1},false);
    for(const a of fieldList){
      const {name,value}=a;
      if(a.required){
        const omitted={...all};delete omitted[name];go('required '+name+' missing',omitted,false);
      }else if(a.source||def.kind==='attributeGroup'||!name.includes(':')){
        go('only '+name,{...mandatory,[name]:value});
      }
      if(a.initial!==undefined)go('explicit default '+name,{...mandatory,[name]:a.initial});
      if(a.invalid!==undefined)go('invalid '+name,{...mandatory,[name]:a.invalid},false);
    }
  };
  for(const def of decls.filter(e=>e.kind==='attributeGroup'))attribute(def,groups[def.name],fields(def));
  for(const def of decls.filter(e=>e.kind==='attribute')){
    const contexts=locations.get(def.id);
    // No schema declaration references this global. v:shape instead
    // declares a separate unqualified attribute of the same local name.
    if(def.q==='o:wrapcoords'){
      assert.equal(contexts,undefined);
      add(def.id,'omitted','v:shape',xml('v:shape'));
      for(const v of ['','mixed','0,0 30,20 50,30']){
        add(def.id,'local '+v,'v:shape',xml('v:shape',{wrapcoords:v}));
        add(def.id,'unbound global '+v,'v:shape',xml('v:shape',{'o:wrapcoords':v}),false);
      }
      continue;
    }
    assert.ok(contexts,def.q);
    const {tag,a}=contexts[0];
    const test=(label,value,ok=true,app=ok)=>add(def.id,label,tag,xml(tag,value===undefined?{}:{[def.q]:value}),ok,app);
    test('omitted');
    test('explicit '+def.type,a.value);
    if(a.initial!==undefined)test('explicit default '+a.initial,a.initial);
    if(a.invalid!==undefined)test('out of domain',a.invalid,false);
    if(def.name==='relid')test('local image','photo');
    if(def.name==='gfxdata'){
      for(const x of ['','   ','QQ==','U D E =','AQID','////'])test('binary '+JSON.stringify(x),x);
      for(const x of ['!','***'])test('lexical '+x,x,true,false);
      for(const x of ['AB==','ABC=','!===','QQ==QQ=='])test('illegal padding '+x,x,false);
    }
    test('same spelling as local relationship','mixed',['xsd:string','r:ST_RelationshipId'].includes(def.type));
    // A foreign attribute sharing the local name must not be treated as o:*.
    add(def.id,'wrong attribute namespace',tag,xml(tag,{['probe:'+def.name]:a.value}),false);
    if(def.type==='xsd:string')for(const v of ['','1pt 50%','文档'])test('string '+JSON.stringify(v),v);
  }
  for(const def of decls.filter(e=>e.kind==='element')){
    const tag=def.q,inner=sample(tag);
    add(def.id,'declared host',tag,host(tag,inner));
    // Each entry point also has a second individually valid subtree.
    // This lets the edit test replace one authored occurrence and hold
    // another occurrence of the same declaration unchanged.
    const type=get('complexType',qualify(def.prefix,def.type));
    const option=fields(type).find(f=>!f.required);
    if(option)add(def.id,'alternate '+option.name,tag,xml(tag,{...required[tag],[option.name]:option.value}));
    else if(tag==='o:clippath')add(def.id,'alternate clip',tag,xml(tag,{'o:v':'m1,1l4,5e'}));
    else if(tag==='v:formulas')add(def.id,'one formula',tag,xml(tag,{},'<v:f eqn="sum 0 2 1"/>'));
    else if(tag==='v:handles')add(def.id,'one handle',tag,xml(tag,{},'<v:h position="0,0"/>'));
    else assert.fail(tag);
    add(def.id,'undeclared child',tag,xml(tag,required[tag],'<probe:unknown/>'),false);
    const swapped=(def.prefix==='v'?'o':'v')+':'+def.name;
    add(def.id,'same name in foreign namespace',tag,host(tag,make('probe:'+def.name)),false);
    add(def.id,'right name under wrong host',tag,host('v:shadow',field('v:shadow',inner)),false);
    if(get('element',swapped))add(def.id,'same local name '+swapped,tag,host(tag,sample(swapped)),false);
  }
  for(const def of types){
    const id=def.id;
    for(const tag of hosts.get(def.q)){
      const go=(label,contents,ok=true,app=ok)=>add(id,label,tag,xml(tag,required[tag],contents),ok,app);
      if(tag==='o:clippath')add(id,'alternate path',tag,xml(tag,{'o:v':'m1,1l4,5e'}));
      const data=fields(def);
      attribute(def,tag,data);
      const model=def.kids.find(c=>['sequence','choice','all'].includes(c.kind));
      if(!model){go('child forbidden','<probe:unknown/>',false);continue}
      if(tag==='o:equationxml'){
        go('missing payload','',false);go('math','<m:oMath/>');go('known element','<v:shape/>');
        go('unknown type','<probe:unknown/>',false);go('two math children','<m:oMath/><m:oMath/>',false);
        continue;
      }
      go('empty children','');
      if(tag==='v:textbox'){
        go('local unknown','<example/>');go('local arbitrary content','<example><probe:child/></example>');
        go('qualified unknown','<probe:unknown/>',false);
        go('empty story','<w:txbxContent/>');
        go('story with text','<w:txbxContent><w:p/></w:txbxContent>');
        go('two local children','<example/><example/>',false);
        go('two stories','<w:txbxContent/><w:txbxContent/>',false);
        go('misplaced block','<w:txbxContent><w:r/></w:txbxContent>',false);
        continue;
      }
      go('undeclared child','<probe:unknown/>',false);
      const elements=model.kids.filter(c=>c.kind==='element');
      const child=item=>sample(elementName(def.prefix,item));
      const group=model.kids.find(c=>c.kind==='group');
      if(group)branches(id,tag);
      if(elements.length){
        const all=elements.map(child);
        go('all in order',all.join(''));
        if(elements.length>1)go('reversed',all.slice().reverse().join(''),model.kind!=='sequence');
        for(const c of elements){
          const item=child(c),name=elementName(def.prefix,c);
          go(name+' single',item);
          go(name+' duplicate',item+item,c.maxOccurs==='unbounded'||model.maxOccurs==='unbounded');
          if(group){
            go(name+' after group','<v:path/>'+item);
            go(name+' before group',item+'<v:path/>',model.kind!=='sequence');
          }
        }
      }
    }
  }
  for(const def of decls.filter(e=>e.kind==='simpleType')){
    const id=def.id;
    const sites=locations.get(def.q)??[];
    const samples=enums.get(def.q);
    const string=!samples.length;
    if(def.q==='o:ST_OLELinkType')sites.push({tag:'o:LinkType',nested:true});
    // ST_CalloutPlacement has no direct consumer. Exercise the real named
    // restriction via xsi:type in an xsd:string Office field.
    if(def.q==='o:ST_CalloutPlacement')sites.push({tag:'o:FieldCodes',nested:true,dynamic:true});
    assert.ok(sites.length,def.q);
    const seen=new Set();
    for(const {tag,a,nested,dynamic} of sites){
      const key=a?.name??tag;
      if(seen.has(key))continue;
      seen.add(key);
      const makeValue=v=>nested?xml(tag,dynamic?{'xsi:type':def.q}:{},v):xml(tag,{...required[tag],[key]:v});
      for(const value of string?['','   ','1.20pt','文档/示例','a'.repeat(256)]:samples)
        add(id,key+' '+JSON.stringify(value),tag,makeValue(value));
      if(string){
        add(id,'illegal structure on free string',tag,xml(tag,{...required[tag],invalid:1}),false);
        add(id,'child in string value',tag,xml(tag,required[tag],'<probe:unknown/>'),false);
      }else{
        for(const v of ['unknown',''])add(id,'unknown '+key+' '+JSON.stringify(v),tag,makeValue(v),false);
      }
    }
  }
  const metadata=decls.map(e=>({id:e.id,name:e.name,kind:e.kind,ns:ns[e.prefix],values:enums.get(e.q)}));
  return {rows,metadata};
}
