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
import {createHash} from 'node:crypto';
import {createCanvas} from '@napi-rs/canvas';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {baseName,main,relations} from './docx-gvml-fixture.mjs';

const modelNs='http://schemas.microsoft.com/office/drawing/2017/model3d';
const animation='http://schemas.microsoft.com/office/drawing/2018/animation';
const drawing='http://schemas.openxmlformats.org/drawingml/2006/main';
const r='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const picture='http://schemas.openxmlformats.org/drawingml/2006/picture';
const modelType='http://schemas.microsoft.com/office/2017/06/relationships/model3d';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
export const book=[baseName],file='word/media/survey.glb',poster='word/media/still.png';
export const dimensions={width:160,height:112};
const width=dimensions.width*12700,height=dimensions.height*12700;
const extent='cx="'+width+'" cy="'+height+'"';
const position='<a:xfrm><a:off x="0" y="0"/><a:ext '+extent+'/></a:xfrm>';
const vertices=[[-.75,-.45,0],[.75,-.45,0],[0,.8,0],[0,-.15,.5]];
const sides=[[0,1,3],[1,2,3],[2,0,3],[0,2,1]];
const angle=36;
function staticView(){
  const canvas=createCanvas(320,224),ctx=canvas.getContext('2d');
  const focus=canvas.height/2/Math.tan(angle*Math.PI/360);
  // Frame 25% of the horizontal track. The camera faces the origin from +Z.
  const points=vertices.map(([x,y,z])=>[canvas.width/2+(x+.1)*focus/(3-z),canvas.height/2-y*focus/(3-z)]);
  for(const [i,face] of sides.slice(0,3).entries()){
    ctx.fillStyle=['#1a506f','#319eab','#7bcbd2'][i];
    ctx.beginPath();ctx.moveTo(...points[face[0]]);
    for(const j of face.slice(1))ctx.lineTo(...points[j]);
    ctx.closePath();ctx.fill();
  }
  return canvas.toBuffer('image/png');
}
function binaryModel(alter){
  const data=[sides.flatMap(face=>face.flatMap(i=>vertices[i])),[0,2],[0,0,0,.4,0,0],[1,1,1,1.2,1.2,1.2]];
  const chunks=data.map(values=>{const b=Buffer.alloc(values.length*4);values.forEach((v,i)=>b.writeFloatLE(v,i*4));return b});
  const bin=Buffer.concat(chunks);
  const object={asset:{version:'2.0'},scene:0,scenes:[{nodes:[0]}],nodes:[{mesh:0}],meshes:[{primitives:[{attributes:{POSITION:0}}]}],
    buffers:[{byteLength:bin.length}],bufferViews:chunks.map((c,i)=>({buffer:0,byteLength:c.length,
      byteOffset:chunks.slice(0,i).reduce((n,buf)=>n+buf.length,0),...(i===0?{target:34962}:{})})),
    accessors:data.map((values,i)=>({bufferView:i,componentType:5126,count:i===1?2:values.length/3,type:i===1?'SCALAR':'VEC3',
      ...(i===0?{min:[-.75,Math.fround(-.45),0],max:[.75,Math.fround(.8),.5]}:i===1?{max:[2],min:[0]}:{})})),
    animations:['translation','scale'].map((path,i)=>({name:i?'Expand':'Shift',
      channels:[{sampler:0,target:{node:0,path}}],samplers:[{input:1,output:2+i,interpolation:'LINEAR'}]}))};
  alter?.(object);
  const json=Buffer.from(JSON.stringify(object));
  const length=Math.ceil(json.length/4)*4;
  const out=Buffer.alloc(28+length+bin.length,32);
  [0x46546c67,2,out.length,length,0x4e4f534a].forEach((v,i)=>out.writeUInt32LE(v,4*i));
  json.copy(out,20);out.writeUInt32LE(bin.length,20+length);out.writeUInt32LE(0x004e4942,24+length);
  bin.copy(out,28+length);
  return out;
}

const marker=(uri,xml)=>'<a:ext uri="urn:survey:'+uri+'">'+xml+'</a:ext>';
export const standalone=marker('display','<an:animPr name="Display" length="1.5s" offset="125ms" auto="0" count="3"><an:extLst/></an:animPr>');
const extensions=marker('poster','<ma:posterFrame animId="0" frame="25000"/>')+standalone+
  marker('track','<ma:embedAnim animId="1"><ma:animPr name="Expand" length="2s" count="indefinite"/></ma:embedAnim>');
const camera='<am:camera><am:pos x="0" y="0" z="10800000"/><am:up dx="0" dy="1" dz="0"/>'+
  '<am:lookAt x="0" y="0" z="0"/><am:perspective fov="'+angle*60000+'"/></am:camera>';
const light='<am:ambientLight><am:clr><a:srgbClr val="DDFFFF"/></am:clr><am:illuminance n="3" d="4"/></am:ambientLight>'+
  '<am:dirLight angularRad="60000" enabled="1"><am:clr><a:srgbClr val="FFFFFF"/></am:clr><am:illuminance n="6" d="5"/>'+
  '<am:pos x="1200000" y="1800000" z="3600000"/><am:lookAt x="0" y="0" z="0"/></am:dirLight>';
const object='<am:model3d r:embed="survey"><am:spPr>'+position+'</am:spPr>'+camera+
  '<am:trans><am:meterPerModelUnit n="1" d="1"/></am:trans><am:raster rName="Survey" rVer="1"><am:blip r:embed="still"/></am:raster>'+
  '<am:extLst>'+extensions+'</am:extLst><am:winViewport/>'+light+'</am:model3d>';
const image='<pic:pic xmlns:pic="'+picture+'"><pic:nvPicPr><pic:cNvPr id="74" name="Static view"/><pic:cNvPicPr/></pic:nvPicPr>'+
  '<pic:blipFill><a:blip r:embed="still"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'+
  '<pic:spPr>'+position+'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>';
const inline=(uri,data,name)=>'<w:drawing><wp:inline><wp:extent '+extent+'/><wp:docPr id="73" name="'+name+'"/>'+
  '<wp:cNvGraphicFramePr><a:graphicFrameLocks noSelect="0"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="'+uri+'">'+
  data+'</a:graphicData></a:graphic></wp:inline></w:drawing>';
const sample='<w:p><w:r><mc:AlternateContent xmlns:am="'+modelNs+'" xmlns:ma="'+animation+'/model3d" xmlns:an="'+animation+'" xmlns:a="'+drawing+'">'+
  '<mc:Choice Requires="am">'+inline(modelNs,object,'Survey prism')+'</mc:Choice><mc:Fallback>'+
  inline(picture,image,'Survey still')+'</mc:Fallback></mc:AlternateContent></w:r></w:p>';
export function modelCopy(input,options={}){
  assert.equal(sha(input),'20d6721f2d3418b1c599b7e249899b94c78bf4e0d0edc9cbf9d3e91a5048d25d');
  const entries=unzipSync(input);
  // D109 has one unqualified VML title. Correct the attribute in this
  // isolated derivative so whole-part validation can cover the fallback.
  const raw=strFromU8(entries[main]);
  assert.equal(raw.split('<v:imagedata title=').length,2);
  const source=raw.replace('<v:imagedata title=','<v:imagedata o:title=');
  const xml=source.replace('</w:p>','</w:p>'+sample);
  assert.ok(xml.includes(sample));
  entries[main]=strToU8(options.edit?.(xml)??xml);
  const add='<Relationship Id="still" Type="'+r+'/image" Target="media/still.png"/>'+
    '<Relationship Id="survey" Type="'+modelType+'" Target="media/survey.glb"/>';
  entries[relations]=strToU8(strFromU8(entries[relations]).replace('</Relationships>',(options.relationship?.(add)??add)+'</Relationships>'));
  const type=path=>'<Override PartName="/'+path+'" ContentType="'+(path===poster?'image/png':'model/gltf-binary')+'"/>';
  entries['[Content_Types].xml']=strToU8(strFromU8(entries['[Content_Types].xml']).replace('</Types>',type(poster)+type(file)+'</Types>'));
  entries[poster]=staticView();
  if (!options.missing)entries[file]=binaryModel(options.model);
  return zipSync(entries);
}
export const properties={kind:'animPr',name:'Display',uri:'urn:survey:display',length:'1.5s',offset:'125ms',count:3,auto:false,extensions:0};
export const command={kind:'word.setImageProperties',drawingId:'73',removeDrawingExtension:properties};
export const findModel=w=>w.blocks.find(b=>b.drawingId==='73')??w.blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId==='73')?.image;
export function verifyModel(output,input){
  const source=unzipSync(input),after=unzipSync(output);
  assert.deepEqual(Object.keys(source).sort(),Object.keys(after).sort());
  assert.deepEqual(Object.keys(source).filter(k=>sha(source[k])!==sha(after[k])),[main]);
  const xml=strFromU8(source[main]);assert.ok(xml.includes(standalone));
  assert.equal(strFromU8(after[main]),xml.replace(standalone,''));
  return {source:sha(input),output:sha(output),poster:sha(after[poster]),relations:sha(after[relations]),...(after[file]?{model:sha(after[file])}:{})};
}

export function modelState(image){
  const {drawingKind,model3d,width,height,placement,resourceId,drawingExtensions=[]}=image;
  return JSON.parse(JSON.stringify({drawingKind,model3d,width,height,placement,resourceId,drawingExtensions}));
}
export function checkModel(value,missing,removed){
  const match=(animId,name)=>missing?{animId,status:'missing-model'}:{animId,status:'matched',clip:{channels:1,name}};
  assert.deepEqual(value,{
    drawingKind:'model3d',...dimensions,resourceId:poster,placement:'inline',drawingExtensions:removed?[]:[properties],
    model3d:{
      source:{status:missing?'missing-model':'embedded',partPath:file,relationshipId:'survey',...(missing?{}:{animationCount:2,mimeType:'model/gltf-binary'})},
      camera:{from:[0,0,10800000],up:[0,1,0],lookAt:[0,0,0],projection:'perspective',fieldOfView:angle*60000},
      viewport:{mode:'window'},
      lights:[{kind:'ambientLight',enabled:true,rgb:'DDFFFF',amount:['3','4']},
        {kind:'dirLight',enabled:true,rgb:'FFFFFF',amount:['6','5'],position:[1200000,1800000,3600000],target:[0,0,0],angularRadius:'60000'}],
      raster:{renderer:'Survey',version:'1',relationshipId:'still'},posterFrame:{...match(0,'Shift'),frame:25000},
      embeddedAnimation:{...match(1,'Expand'),properties:{name:'Expand',length:'2s',offset:'0',count:'indefinite',auto:true,extensions:0}},
    },
  });
}
