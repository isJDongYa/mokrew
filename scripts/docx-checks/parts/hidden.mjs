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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strToU8,strFromU8} from 'fflate';
import {open,act,roundtrip,at,attr,tree,sha,record,pack,sample,out,nodes,children,main,exact} from './fixture.mjs';
const base=sample('docx-92-basin-shape-guides.docx'),parts=unzipSync(base),body=strFromU8(parts[main]);
const draw='http://schemas.openxmlformats.org/drawingml/2006/main';
const a14='http://schemas.microsoft.com/office/drawing/2010/main';
const solid=color=>'<a:solidFill><a:srgbClr val="'+color+'"/></a:solidFill>';
const effect=radius=>'<a:effectLst><a:glow rad="'+radius+'"><a:srgbClr val="222288"/></a:glow></a:effectLst>';
const scene=(prst,dir)=>'<a:camera prst="'+prst+'"/><a:lightRig rig="threePt" dir="'+dir+'"/>';
const kinds={fill:'hiddenFill',line:'hiddenLine',effects:'hiddenEffects',scene3d:'hiddenScene3d',sp3d:'hiddenSp3d'};
const active={fill:'solidFill',line:'ln',effects:'effectLst',scene3d:'scene3d',sp3d:'sp3d'};
const prior={fill:solid('CC3310'),line:solid('E3D944'),effects:effect(38100),scene3d:scene('isometricTopDown','tl'),sp3d:'<a:bevelT w="63500" h="12700"/>'};
const direct=effect(12700)+'<a:scene3d>'+scene('orthographicFront','t')+'</a:scene3d>'+
 '<a:sp3d extrusionH="25400"><a:bevelT w="25400" h="38100"/></a:sp3d>';
function operand(property){
 const name=kinds[property];
 const attributes=property==='line'?' w="50800"':property==='sp3d'?' extrusionH="63500"':'';
 const uri=property==='fill'?'{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}':'urn:fixture:'+name;
 return '<a:ext uri="'+uri+'"><a14:'+name+' xmlns:a14="'+a14+'"'+attributes+'>'+prior[property]+'</a14:'+name+'></a:ext>';
}
const section=Object.keys(kinds).map(operand).join('');
const variant=(xml=section)=>pack({...parts,[main]:strToU8(body.replace(/<\/[\w.-]+:spPr>/u,direct+
 '<a:extLst>'+xml+'</a:extLst>$&'))});
const source=variant();
const image=ast=>ast.word.blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId==='920').image;
const observed=(xml,property)=>{
 const props=at(xml,'spPr'),tag=active[property];
 const activeNode=children(props,tag,draw)[0];
 const dormant=nodes(props,kinds[property],a14)[0];
 const summary=n=>[n.attributes.filter(a=>a.name.prefix!=='xmlns').map(a=>[a.name.localName,a.value]),children(n).map(exact)];
 const take=n=>['line','scene3d','sp3d'].includes(property)?summary(n):exact(n);
 return {visible:activeNode?sha(JSON.stringify(take(activeNode))):null,
   stored:sha(JSON.stringify(['line','scene3d','sp3d'].includes(property)?summary(dormant):take(children(dormant)[0])))};
};
const before=open('saved.docx',source);
const initial=Object.fromEntries(Object.keys(kinds).map(p=>[p,observed(tree(before.ast()),p)]));
const nearby=ast=>sha(JSON.stringify(nodes(tree(ast),'drawing').slice(1).map(exact)));
const witness=nearby(before.ast());
assert.equal(image(before.ast()).stroke,'#245443');assert.equal(image(before.ast()).fill,'#4B8B75');
const command=(property,visible)=>({kind:'word.setImageProperties',drawingId:'920',shapeVisibility:{property,visible}});
await validate(base,'baseline');
await validate(source,'input');
if(process.env.MOKREW_DOCX_CASE==='probe'){
 console.log('Before',image(before.ast()).shapeVisibility);
 try{
  console.log('After',before.apply(command('fill',false)).changed,image(before.ast()).fill);
 }catch(e){console.log(e.message)}
 before.close();process.exit();
}
before.close();
const rows=[];
const current=(ast,p)=>observed(tree(ast),p);
const visible=Object.fromEntries(Object.keys(kinds).map(p=>[p,true]));
const op=(property,open)=>({...visible,[property]:open});
function verify(ast,p,isVisible){
 const shape=image(ast),xml=tree(ast);
 assert.equal(shape.drawingKind,'shape');
 assert.deepEqual(shape.shapeVisibility,op(p,isVisible));
 assert.equal(shape.fill,p==='fill'&&!isVisible?'transparent':'#4B8B75');
 assert.equal(shape.stroke,p==='line'&&!isVisible?'transparent':'#245443');
 if(p!=='line'||isVisible)assert.equal(shape.strokeWidth,25400);
 assert.equal(nearby(ast),witness);
 for(const item of Object.keys(kinds)){
    const state=current(ast,item);
    if(p!==item){assert.deepEqual(state,initial[item]);continue}
    assert.equal(state.stored,initial[item].visible);
    if(isVisible)assert.equal(state.visible,initial[item].visible);
    else assert.notEqual(state.visible,initial[item].visible);
 }
 const target=at(xml,'spPr');
 assert.equal(children(target,'extLst',draw).length,1);
 assert.equal(children(target).at(-1).name.localName,'extLst');
 return {visibility:shape.shapeVisibility,fill:shape.fill,stroke:shape.stroke,state:current(ast,p),neighbors:witness};
}
async function validate(bytes,name){
 const s=open(name+'.docx',bytes);
 try{
   const result=await s.validateSchema(undefined,main);
   assert.equal(result.checkedParts,1);
   // ISO-only validation lacks the Office 2010 wordprocessingShape declaration.
   assert.equal(result.issueCount,3);assert.equal(result.issues.length,3);
   for(const issue of result.issues)assert.match(issue.detail,/wordprocessingShape\}wsp.*No matching global element/u);
 }finally{s.close()}
}
const inspect=s=>s.read({scope:'drawings',id:'920'}).word.item;
const rejected=(s,cmd)=>{
 const prior=s.ast();assert.throws(()=>s.apply(cmd),/appearance|visibility|standalone/i);
 assert.strictEqual(s.ast(),prior);
};
for(const property of Object.keys(kinds)){
 assert.notEqual(initial[property].visible,initial[property].stored);
 for(const bad of [section+operand(property),section.replace(operand(property),''),section.replace(operand(property),operand(property).replaceAll(a14,'urn:test:other'))]){
   const invalid=open('invalid.docx',variant(bad));
   try{
    assert.equal(inspect(invalid).shapeVisibility?.[property],undefined);
    rejected(invalid,command(property,false));
   }finally{invalid.close()}
 }
 let bytes=source;
 for(const isVisible of [false,true]){
  const mode=isVisible?'on':'off',name='appearance-'+property+'-'+mode;
  rows.push(roundtrip(name,bytes,s=>{
    const pending=inspect(s);
    assert.deepEqual(pending.shapeVisibility,op(property,!isVisible));
    assert.ok(pending.operations.includes('word.setImageProperties'));
    rejected(s,command(property,!isVisible));
    rejected(s,{...command(property,isVisible),width:22});
    const before=current(s.ast(),property);
    act(s,command(property,isVisible));
    assert.deepEqual(inspect(s).shapeVisibility,op(property,isVisible));
    return {base:sha(base),before,operation:command(property,isVisible)};
  },ast=>verify(ast,property,isVisible)));
  const read=mode=>readFileSync(join(out,name+'-'+mode+'.docx'));
  bytes=read('incremental');
  await validate(bytes,name+'-delta');
  await validate(read('full'),name+'-full');
  console.log(name);
 }
}
record('hidden',rows);
