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
import { Socket } from 'node:net';
import { unzipSync,zipSync } from 'fflate';
import { a,a14,a15,mc,xml1,utf8,ext,wrap,replace,dormant,dormantFixture } from './pptx-native-drawing-data.mjs';
import { open,saved,hash,evidence,select,shape,slide,bytes,cmd,switchProperty,batch,apply,round,finish } from './pptx-drawing-roundtrip.mjs';

const originalCompatibility='comparison-71-native-transitional-edit-reopened.pptx';
round(originalCompatibility,'control-reference','OX-001',undefined,doc=>{
  const before=()=>{
    const flags=shape(doc,'302').drawingExtensions.items;
    assert.equal(flags[0].attributes.spid,'_x0000_s1027');assert.equal(flags[0].host,'cNvPr');
    assert.equal(slide(doc).legacy.references.length,2);
  };
  apply(doc,switchProperty('compatExt','remove','302'),before,()=>assert.equal(shape(doc,'302').drawingExtensions?.total??0,0));
  return {remaining:slide(doc).legacy.references.map(x=>x.legacyShapeId)};
},(doc,{remaining})=>{
  assert.deepEqual(remaining,['_x0000_s1026']);
  assert.deepEqual(slide(doc).legacy.references.map(x=>x.legacyShapeId),remaining);
  assert.equal(shape(doc,'302').name,'Hidden survey spare');
},pkg=>assert(!utf8(pkg[xml1]).includes('compatExt')));
const seven='pptx-07-tables-and-charts.pptx';
const propertyKeys=Object.keys(dormant);
const hiddenValues=doc=>{
  const p=shape(doc);assert.equal(p.fill.kind,'none');assert.equal(p.line.kind,'none');assert.equal(p.effects.items.length,0);
  assert.equal(p.appearance3d,undefined);assert(p.drawingExtensions.items.every(item=>item.visible===false));
};
const visibleValues=doc=>{
  const p=shape(doc);
  assert.equal(p.fill.color,'#20AB7D');assert.equal(p.line.width,2);assert.equal(p.line.color,'#114477');
  assert.equal(p.effects.items[0].type,'glow');assert.equal(p.effects.items[0].radius,3);
  assert.equal(p.appearance3d.scene.camera.preset,'perspectiveFront');assert.equal(p.appearance3d.format.material,'metal');
  assert.equal(p.appearance3d.format.extrusion,6);assert(p.drawingExtensions.items.every(item=>item.visible===true));
};
const initial=dormantFixture(bytes(seven));
const ids='OX-003 OX-004 OX-005 OX-006 OX-007';
const stack=operation=>batch(propertyKeys.map(key=>switchProperty(key,operation)));
round(seven,'dormant-properties',ids,initial,doc=>{
  assert.throws(()=>doc.apply(switchProperty('hiddenFill','remove')),/requires preservation/u);
  assert.throws(()=>doc.apply(switchProperty('hiddenLine','show','2','cNvPr')),/Missing or ambiguous/u);
  assert.throws(()=>doc.apply(batch([switchProperty('hiddenFill'),switchProperty('notAllowed')])),/Missing or ambiguous/u);
  apply(doc,stack('show'),()=>hiddenValues(doc),()=>visibleValues(doc));
  return {keys:shape(doc).drawingExtensions.items.map(item=>item.kind)};
},visibleValues,pkg=>{
  const s=utf8(pkg[xml1]);
  for(const key of propertyKeys)assert(s.includes(dormant[key]));
});
const activated=saved('dormant-properties-incremental.pptx');
round(seven,'return-to-hidden',ids,activated,doc=>{
  apply(doc,stack('hide'),()=>visibleValues(doc),()=>hiddenValues(doc));
  return {hidden:shape(doc).drawingExtensions.items.map(item=>item.kind)};
},hiddenValues,(pkg,base,data,doc)=>{
  apply(doc,stack('show'),()=>hiddenValues(doc),()=>visibleValues(doc));
});
round(seven,'stale-fill','OX-004',dormantFixture(bytes(seven),true),doc=>{
  const active=()=>assert.equal(shape(doc).fill.color,'#CC4499');
  active();assert.equal(doc.apply(switchProperty('hiddenFill')).changed,false);active();
  apply(doc,switchProperty('hiddenFill','hide'),active,()=>assert.equal(shape(doc).fill.kind,'none'));
  return {visible:'CC4499',inactive:'20AB7D'};
},doc=>assert.equal(shape(doc).fill.kind,'none'),(pkg,base,data,doc)=>{
  assert(!utf8(pkg[xml1]).includes(data.inactive));
  apply(doc,switchProperty('hiddenFill'),()=>assert.equal(shape(doc).fill.kind,'none'),()=>assert.equal(shape(doc).fill.color,'#CC4499'));
});
const pictures='pptx-23-picture-editing-and-shared-assets.pptx';
const groups='pptx-27-decorative-reading-order-and-group-layers.pptx';
const theme='http://schemas.microsoft.com/office/thememl/2012/main';
const prefix='http://schemas.microsoft.com/office/drawing/';
const current='{A1191290-1112-4312-8287-339D4BD8D1D2}',deprecated='{11129822-2255-4499-8AA1-000093988422}';
function addMetadata() {
  const pkg=unzipSync(bytes(pictures));
  const plain='<a15:backgroundPr xmlns:a15="'+a15+'" bwMode="gray" targetScreenSize="1024x768"/>';
  const link='<hc:hlinkClr xmlns:hc="'+prefix+'2018/hyperlinkcolor" val="tx"/>';
  const mark='<cl:classification xmlns:cl="'+prefix+'2020/classificationShape" classificationOutcomeType="watermark"/>';
  const script='<sl:scriptLink xmlns:sl="'+prefix+'2021/scriptlink" val="https://scripts.invalid/never"/>';
  const live='<lf:liveFeedProps xmlns:lf="'+prefix+'2021/livefeed"><lf:backgroundProps/></lf:liveFeedProps>';
  const embed='<o:oembed xmlns:o="http://schemas.microsoft.com/office/word/2020/oembed" oEmbedUrl="https://embed.invalid/preview" mediaType="video" picLocksAutoForOEmbed="1"/>';
  const signature='<a15:signatureLine xmlns:a15="'+a15+'" xmlns:t="'+theme+'" id="'+current+'" t:id="'+deprecated+'" isSignatureLine="1" allowComments="1"/>';
  const object='<a15:objectPr xmlns:a15="'+a15+'" objectId="Control12" isActiveX="0" linkType="Embedded"/>';
  const sketch='<sk:lineSketchStyleProps xmlns:sk="'+prefix+'2018/sketchyshapes" sd="487"><sk:type><sk:lineSketchFreehand/></sk:type></sk:lineSketchStyleProps>';
  replace(pkg,xml1,/<p:pic><p:nvPicPr><p:cNvPr id="5"[^]*?<\/p:pic>/u,pic=>{
    const linkMarkup='<a:hlinkClick r:id="rIdGaugeGuide" tooltip="Inspection guide">'+wrap(ext(link,'urn:link'))+'</a:hlinkClick>';
    return pic.replace(/<a:extLst>([^]*?)<\/a:extLst><a:hlinkClick [^>]*\/>/u,(_,original)=>
      linkMarkup+wrap(original+ext(plain,'urn:bg')+ext(mark,'urn:mark')+ext(script,'urn:script')))
      .replace('</p:cNvPicPr>',wrap(ext(object,'urn:object')+ext(signature,'{F385189D-CB6C-4498-A905-10932F83BE7A}')+ext(embed,'urn:embed')+ext(live,'urn:live'))+'</p:cNvPicPr>')
      .replace('</p:spPr>',wrap(ext(sketch,'urn:sketch'))+'</p:spPr>');
  });
  return zipSync(pkg);
}
const picture=addMetadata(),control=doc=>shape(doc,'5');
const flags=(doc,id)=>Object.fromEntries((shape(doc,id).drawingExtensions?.items??[]).map(item=>[item.kind,item]));
const info=k=>Object.fromEntries(Object.entries(k).map(([key,item])=>[key,item.attributes]));
const move=(id,bounds)=>cmd('setShapeTransform',id,{bounds});
const copy=(id)=>cmd('duplicateShape',id,{name:'New marker',offsetX:65000,offsetY:50000});
function paired(doc,id) {
  const old=shape(doc,id).bounds,prior=flags(doc,id);
  const next={...old,x:old.x+13000,y:old.y+51000};
  const created=()=>slide(doc).elements.find(e=>e.name==='New marker');
  apply(doc,move(id,next),()=>assert.deepEqual(shape(doc,id).bounds,old),()=>assert.deepEqual(shape(doc,id).bounds,next));
  apply(doc,copy(id),()=>assert.equal(created(),undefined),()=>assert(created()));
  return {id,copy:created().id,bounds:next,attributes:info(prior)};
}
function checkPair(doc,{id,copy,bounds,attributes}) {
  assert.deepEqual(shape(doc,id).bounds,bounds);
  assert.deepEqual(shape(doc,copy).bounds,{...bounds,x:bounds.x+65000,y:bounds.y+50000});
  for(const n of [id,copy])assert.deepEqual(info(flags(doc,n)),attributes);
}
const dial=Socket.prototype.connect,fetch=globalThis.fetch;
let blocked=0;
try {
  const reject=()=>{blocked++;throw new Error('External action while reading local content')};
  Socket.prototype.connect=reject;globalThis.fetch=reject;
  round(pictures,'image-extensions','OX-052 OX-054 OX-055 OX-098 OX-099 OX-100',picture,doc=>{
    const data=paired(doc,'5');
    const choices=flags(doc,'5');
    assert.equal(choices.signatureLine.attributes.id,current);
    assert.equal(choices.objectPr.attributes.objectId,'Control12');
    assert.equal(choices.backgroundPr.attributes.targetScreenSize,'1024x768');
    assert.equal(choices.signatureLine.host,'cNvPicPr');
    assert.equal(choices.backgroundPr.host,'cNvPr');
    assert.equal(choices.objectPr.host,'cNvPicPr');
    assert.throws(()=>doc.apply(switchProperty('scriptLink','remove','5')),/requires preservation/u);
    return {...data,resourceId:control(doc).resourceId,imageHash:hash(doc.readPreviewResource(control(doc).resourceId).bytes)};
  },(doc,data)=>{
    checkPair(doc,data);
    for(const id of ['5',data.copy]) {
      assert.equal(shape(doc,id).resourceId,data.resourceId);
      assert.equal(hash(doc.readPreviewResource(data.resourceId).bytes),data.imageHash);
      const choices=flags(doc,id);
      assert.equal(choices.oembed.execution,'disabled');assert.equal(choices.scriptLink.execution,'disabled');
      assert.equal(choices.oembed.attributes.mediaType,'video');
      assert.equal(choices.liveFeedProps.execution,'disabled');
      assert.deepEqual(choices.liveFeedProps.children,['backgroundProps']);
      assert.equal(choices.signatureLine.deprecatedId,true);
      assert(!JSON.stringify(shape(doc,id)).includes('scripts.invalid'));
    }
    doc.preview({view:'pptx-agent-page',selector:{page:1,width:360}});
    assert.equal(blocked,0);
  },pkg=>{
    for(const item of ['https://scripts.invalid/never','https://embed.invalid/preview','lf:backgroundProps',current,deprecated])
      assert.equal(utf8(pkg[xml1]).split(item).length-1,2);
  });
} finally {Socket.prototype.connect=dial;globalThis.fetch=fetch}
evidence.externalCalls=blocked;
round(pictures,'remove-individual-properties','OX-014 OX-092 OX-096 OX-097',picture,doc=>{
  const before=flags(doc,'5'),tracking=control(doc).clickAction;
  assert.equal(before.hlinkClr.attributes.val,'tx');
  assert.equal(before.hlinkClr.host,'hlinkClick');
  assert.equal(before.classification.attributes.classificationOutcomeType,'watermark');
  assert.equal(before.lineSketchStyleProps.sketch,'lineSketchFreehand');
  assert.equal(before.lineSketchStyleProps.attributes.sd,'487');
  assert.equal(before.signatureLine.deprecatedId,true);
  for(const key of ['legacySignatureId','hlinkClr','lineSketchStyleProps','classification']) {
    const exists=()=>key==='legacySignatureId'?!!flags(doc,'5').signatureLine.deprecatedId:!!flags(doc,'5')[key];
    apply(doc,switchProperty(key,'remove','5'),()=>assert(exists()),()=>assert(!exists()));
  }
  return {before,tracking};
},(doc,{tracking})=>{
  const after=flags(doc,'5');
  assert.deepEqual(control(doc).clickAction,tracking);
  assert.equal(after.signatureLine.attributes.id,current);
  assert.equal(after.signatureLine.deprecatedId,undefined);
  for(const key of ['hlinkClr','lineSketchStyleProps','classification'])assert.equal(after[key],undefined);
  assert.equal(after.objectPr.attributes.objectId,'Control12');
},pkg=>{
  const xml=utf8(pkg[xml1]);
  for(const removed of [deprecated,'hc:hlinkClr','cl:classification','sk:lineSketchStyleProps'])assert(!xml.includes(removed));
  for(const kept of [current,'a15:signatureLine','a15:backgroundPr','rIdGaugeGuide','sl:scriptLink'])assert(xml.includes(kept));
});

const groupFixture=unzipSync(bytes(groups));
replace(groupFixture,xml1,/<p:grpSp><p:nvGrpSpPr><p:cNvPr id="43"[^]*?<\/p:nvGrpSpPr>/u,
  item=>item.replace('<p:cNvGrpSpPr/>','<p:cNvGrpSpPr>'+wrap(ext('<a15:nonVisualGroupProps xmlns:a15="'+a15+'" isLegacyGroup="1"/>','{F59B8463-F414-42E2-B3A4-FFEF48DC7170}'))+'</p:cNvGrpSpPr>'));
round(groups,'group-extensions','OX-053',zipSync(groupFixture),doc=>paired(doc,'43'),(doc,data)=>{
  checkPair(doc,data);
  assert.equal(flags(doc,'43').nonVisualGroupProps.attributes.isLegacyGroup,'1');
  assert.equal(shape(doc,data.copy).childCount,shape(doc,'43').childCount);
},pkg=>assert.equal(utf8(pkg[xml1]).split('a15:nonVisualGroupProps').length-1,2));
const nativePic=unzipSync(bytes(pictures)),picNs='http://schemas.openxmlformats.org/drawingml/2006/picture';
const styleRef=(kind,idx)=>'<a:'+kind+'Ref idx="'+idx+'"><a:schemeClr val="accent1"/></a:'+kind+'Ref>';
const pictureMarkup='<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="98" name="Nested DrawingML picture"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'+
  '<p:xfrm><a:off x="132000" y="312000"/><a:ext cx="1260000" cy="924000"/></p:xfrm><a:graphic><a:graphicData uri="'+picNs+'">'+
  '<pic:pic xmlns:pic="'+picNs+'" xmlns:pic14="'+prefix+'2010/picture" xmlns:mc="'+mc+'" mc:Ignorable="pic14">'+
  '<pic:nvPicPr><pic:cNvPr id="1" name="Inside picture"/><pic:cNvPicPr/></pic:nvPicPr>'+
  '<pic:blipFill><a:blip r:embed="R523f8922342e408a"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'+
  '<pic:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>'+wrap(ext('<a14:shadowObscured xmlns:a14="'+a14+'" val="1"/>','{53640926-AAD7-44D8-BBD7-CCE9431645EC}'))+'</pic:spPr>'+
  '<pic14:style>'+styleRef('ln',1)+styleRef('fill',2)+styleRef('effect',3)+styleRef('font','minor')+'</pic14:style>'+
  '<pic14:extLst>'+ext('<qa:stamp xmlns:qa="urn:keep" id="17"/>','urn:metadata')+'</pic14:extLst>'+
  '</pic:pic></a:graphicData></a:graphic></p:graphicFrame>';
replace(nativePic,xml1,'</p:spTree>',pictureMarkup+'</p:spTree>');
round(pictures,'picture-host','OX-011 OX-056 OX-057',zipSync(nativePic),doc=>{
  const data=paired(doc,'98');
  const marker=()=>flags(doc,'98').shadowObscured;
  assert.equal(marker().attributes.val,'1');
  apply(doc,switchProperty('shadowObscured','remove','98'),()=>assert(marker()),()=>assert(!marker()));
  return data;
},(doc,data)=>{
  assert.deepEqual(shape(doc,'98').bounds,data.bounds);
  assert.deepEqual(shape(doc,data.copy).bounds,{...data.bounds,x:data.bounds.x+65000,y:data.bounds.y+50000});
  for(const id of ['98',data.copy]) {
    assert.deepEqual(shape(doc,id).graphicPicture,{references:{lnRef:'1',fillRef:'2',effectRef:'3',fontRef:'minor'},extensionUris:['urn:metadata']});
    assert.equal(shape(doc,id).resourceId,control(doc).resourceId);
  }
  assert.equal(flags(doc,'98').shadowObscured,undefined);assert.equal(flags(doc,data.copy).shadowObscured.attributes.val,'1');
},pkg=>{
  assert.equal(utf8(pkg[xml1]).split('pic14:style>').length-1,4);
  assert.equal(utf8(pkg[xml1]).split('mc:Ignorable="pic14"').length-1,2);
  assert.equal(utf8(pkg[xml1]).split('a14:shadowObscured').length-1,1);
});

const modelFile='vendor-interop/powerpoint/model3d.pptx';
const family={name:'Office Theme',id:'{2E142A2C-CD16-42D6-873A-C26D2A0506FA}',variantId:'{1BDDFF52-6CD6-40A5-AB3C-68EB2F1E4D0A}'};
const nativeTheme='ppt/theme/theme1.xml',newTheme='ppt/theme/theme3.xml';
const template='pptx-54-theme-gallery-and-font-replacement.pptx',appearance=unzipSync(bytes(template));
const familyExt=utf8(unzipSync(bytes(modelFile))[nativeTheme]).match(/<a:extLst><a:ext uri="\{05A4C25C[^]*?<\/a:extLst>/u)[0];
replace(appearance,newTheme,'</a:theme>',familyExt+'</a:theme>');
const summary=(doc,page=1)=>select(doc,'slide',{page}).slide.theme;
round(template,'theme-override','OX-013',zipSync(appearance),doc=>{
  const orig=summary(doc,4).colors.accent1;
  apply(doc,{kind:'presentation.setPresentationTheme',themePartPath:newTheme},
    ()=>assert.equal(summary(doc).family,undefined),()=>assert.deepEqual(summary(doc).family,family));
  return {family,originalOverride:orig};
},(doc,{originalOverride})=>{
  for(const n of [1,4])assert.deepEqual(summary(doc,n).family,family);
  assert.equal(summary(doc,4).overridePartPath,'ppt/theme/harborSunset.xml');
  assert.equal(summary(doc,4).colors.accent1,originalOverride);
  assert.notEqual(summary(doc).colors.accent1,originalOverride);
},(pkg,base)=>{for(const t of [newTheme,nativeTheme,'ppt/theme/harborSunset.xml'])assert.deepEqual(pkg[t],base[t])},false);

const glb='ppt/media/model3d1.glb';
const raster='ppt/media/image1.png';
const animation=prefix+'2018/animation/model3d';
const mathInfo=doc=>select(doc,'model3d',{shapeId:'2'}).models.items[0];
function animatedModel(file) {
  const base=Buffer.from(file);
  const size=base.readUInt32LE(12),json=JSON.parse(base.subarray(20,20+size));
  const old=base.subarray(28+size);
  assert.equal(old.length,json.buffers[0].byteLength);
  const timeline=Buffer.alloc(32);
  timeline.writeFloatLE(2,4);timeline.writeFloatLE(1,20);
  const firstView=json.bufferViews.length,firstAccessor=json.accessors.length;
  json.bufferViews.push({buffer:0,byteOffset:old.length,byteLength:8},{buffer:0,byteOffset:old.length+8,byteLength:24});
  json.accessors.push({bufferView:firstView,componentType:5126,count:2,min:[0],max:[2],type:'SCALAR'},
    {bufferView:firstView+1,componentType:5126,count:2,type:'VEC3'});
  json.animations=[{name:'Cube translation',samplers:[{input:firstAccessor,output:firstAccessor+1,interpolation:'LINEAR'}],
    channels:[{sampler:0,target:{node:0,path:'translation'}}]}];
  json.buffers[0].byteLength+=32;
  let header=JSON.stringify(json);
  while(Buffer.byteLength(header)%4)header+=' ';
  const chunks=[Buffer.from(base.subarray(0,20)),Buffer.from(header),Buffer.from(base.subarray(20+size,28+size)),old,timeline];
  chunks[0].writeUInt32LE(chunks[1].length,12);chunks[2].writeUInt32LE(old.length+timeline.length,0);
  const full=Buffer.concat(chunks);full.writeUInt32LE(full.length,8);return full;
}
for(const mode of ['present','missing','invalid-index','remove']) {
  const pkg=unzipSync(bytes(modelFile)),animId=mode==='invalid-index'?4:0;
  const marker='<am3d:extLst xmlns:ma="'+animation+'">'+
    ext('<ma:posterFrame animId="0" frame="37500"/>','urn:poster')+
    ext('<ma:embedAnim animId="'+animId+'"><ma:animPr name="Rise" length="2s" count="3" auto="0" offset="120ms"/></ma:embedAnim>','urn:animation')+
    '</am3d:extLst>';
  replace(pkg,xml1,'<am3d:objViewport',marker+'<am3d:objViewport');
  if(mode==='missing') {
    delete pkg[glb];
    // Dangling package targets are rejected independently. With no model
    // binding, the raster and poster remain available for static review.
    assert.throws(()=>open('dangling-model.pptx',zipSync(pkg)),/missing|relationship target/iu);
    replace(pkg,xml1,'<am3d:model3d r:embed="rId2">','<am3d:model3d>');
    replace(pkg,'ppt/slides/_rels/slide1.xml.rels',/<Relationship Id="rId2"[^>]*\/>/u,'');
  }else pkg[glb]=animatedModel(pkg[glb]);
  round(modelFile,'animation-'+mode,'OX-013 OX-093 OX-094 OX-095',zipSync(pkg),doc=>{
    const p=mathInfo(doc),initial=p.fallback.bounds;
    assert.throws(()=>doc.apply(move('2',{...initial,x:initial.x+125000})),/noMove/u);
    const after=initial;
    const old=shape(doc).description;
    apply(doc,cmd('setShapeAltText','2',{description:'Cube poster'}),()=>assert.equal(shape(doc).description,old),
      ()=>assert.equal(shape(doc).description,'Cube poster'));
    if(mode==='remove')apply(doc,switchProperty('animPr','remove','2','embedAnim'),
      ()=>assert(mathInfo(doc).embeddedAnimation),()=>assert.equal(mathInfo(doc).embeddedAnimation,undefined));
    return {after,source:p.sources.embedded?.relationshipId,poster:p.posterFrame,animation:p.embeddedAnimation};
  },(doc,{after,source})=>{
    const data=mathInfo(doc);
    assert.deepEqual(summary(doc).family,family);
    assert.equal(source,mode==='missing'?undefined:'rId2');assert.equal(data.posterFrame.frame,37.5);
    assert.equal(data.posterFrame.status,mode==='missing'?'missing-model':'matched');
    assert.equal(data.raster.resourceId,raster);assert.equal(data.raster.relationshipId,'rId3');
    assert.deepEqual(data.fallback.bounds,after);
    assert.equal(data.fallback.resourceId,raster);
    if(mode==='remove')assert.equal(data.embeddedAnimation,undefined);
    else {
      const item=data.embeddedAnimation;
      assert.equal(item.status,mode==='missing'?'missing-model':mode==='invalid-index'?'missing-clip':'matched');
      assert.equal(item.animationId,animId);
      if(mode==='present')assert.equal(item.clipName,'Cube translation');
      assert.deepEqual(item.properties,{name:'Rise',length:'2s',count:'3',auto:'0',offset:'120ms'});
    }
  },(parts,source)=>{
    for(const p of [glb,raster])assert.deepEqual(parts[p],source[p]);
    const xml=utf8(parts[xml1]);assert(xml.includes('ma:posterFrame'));
    assert.equal(xml.includes('ma:embedAnim'),mode!=='remove');
  });
}
finish('native-drawing-data');
