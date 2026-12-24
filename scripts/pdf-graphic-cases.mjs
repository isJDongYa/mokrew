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
import { sha as digest } from './pdf-edit-cycle.mjs';

const cmd=(operation,fields)=>({operation,pageNumber:1,...fields});
const select=(objects,type)=>objects.filter(o=>o.type===type).map(o=>o.item);
const objects=async(query,page=1)=>(await query('objects',{page,limit:100})).items;
const paths=async ctx=>select(await objects(ctx.query),'path');
const forms=async ctx=>select(await objects(ctx.query),'form');
const byPath=(operation,index,fields)=>async(_,ctx)=>cmd(operation,{target:(await paths(ctx))[index].source,...fields});
const byForm=(operation,index,fields)=>async(_,ctx)=>cmd(operation,{target:(await forms(ctx))[index].source,...fields});
const colors=async ctx=>(await ctx.view()).pages[0].renderOps.filter(o=>o.type==='setFillColor').map(o=>o.color);
const imageCommand=async(ctx,operation,options)=>{
  const image=select(await objects(ctx.query),'image')[0];
  return cmd(operation,{imageName:image.name,target:image.editTarget,...options});
};
async function capture(query,ctx) {
  const items=await objects(query);
  const {pageId}=await query('page',{page:1});
  const [, ,n,g]=pageId.split(':');
  const {value}=await query('object',{objectNumber:Number(n),generationNumber:Number(g)});
  return {paths:select(items,'path'),forms:select(items,'form'),images:select(items,'image'),
    groups:value.entries.MokrewShapeGroups??[],colors:await colors(ctx)};
}
const graphic=(id,file,edit,verify,options={})=>({id:'KM3-'+String(id).padStart(3,'0'),file,capture,edit,verify,...options});
const shape=cmd('addVectorShape',{shape:'triangle',x:35,y:52,width:60,height:33,fillColor:[.5,.25,.75]});
const rectangle=cmd('addVectorShape',{shape:'rectangle',x:65,y:61,width:40,height:48,fillColor:[.25,.6,.5]});
const pair=async({apply})=>{await apply(shape);await apply(rectangle)};
const group=async(ctx,operation)=>cmd(operation,{targets:(await paths(ctx)).slice(-2).map(o=>o.source)});
const panel='84-shared';
const triangle=cmd('addReusableForm',{shape:'triangle',x:42,y:34,width:70,height:62,fillColor:[.6,.1,.8]});
const detach=byForm('detachFormInstance',0);
const rgb=[0,.6,.25];
const source=s=>s.forms.map(o=>o.source.formObjectNumber);
const geometry=({points,matrix,stroke,fill,clips})=>({points,matrix,stroke,fill,clips:clips?.map(({points,matrix,rule})=>({points,matrix,rule}))});
const sameGeometry=(a,b)=>assert.deepEqual(a.map(geometry),b.map(geometry));
const shift=(item,x,y)=>({...item,matrix:item.matrix.map((n,i)=>n+(i===4?x:i===5?y:0))});
const imageState=async(query,ctx)=>{
  const raw=await ctx.view();
  const image=raw.pages[0].images[0];
  return {...await capture(query,ctx),
    original:digest(await ctx.resource(image.imageUrl.replace(/^echo-resource:/,'')))};
};
const shared=(a,b)=>{
  const after=source(a),before=source(b);
  assert.notEqual(after[0],before[0]);
  assert.deepEqual(after.slice(2),before.slice(2));
  sameGeometry(a.paths,b.paths);
};
const vertices=[78,237,195,237,218,304,207,349,159,347,91,347,79,301,125,256,170,256,170,312,125,312];
export const cases=[
  graphic(2,49,(_,ctx)=>cmd('addImageWatermark',{lastPage:2,mimeType:'image/png',
    dataBase64:ctx.sample('surface-49-canal-blueprint.png').toString('base64'),opacity:.35,positionX:.5,positionY:.5,rotationDegrees:15}),
    async(a,b,{query})=>{
      assert.equal(a.images.length,1);
      assert.equal(a.images[0].opacity,.35);
      assert.ok(a.images[0].paintOrder>a.paths.at(-1).source.paintOrder);
      assert.equal(select(await objects(query,2),'image')[0].opacity,.35);
      assert.deepEqual(a.pages.slice(2),b.pages.slice(2));
    }),
  graphic(7,'A',(_,ctx)=>imageCommand(ctx,'setImageCrop',{left:0,top:.25,right:0,bottom:0}),
    (a,b)=>{
      assert.equal(a.original,b.original);
      assert.deepEqual(a.images[0].transform,b.images[0].transform);
      assert.equal(a.images[0].editableCrop.top,.25);
    },{capture:imageState,
      followup:ctx=>imageCommand(ctx,'setImageCrop',{left:0,top:0,right:0,bottom:0}),
      verifyFollowup:a=>assert.equal(a.images[0].editableCrop?.top??0,0)}),
  graphic(8,'A',(_,ctx)=>imageCommand(ctx,'setImageOpacity',{opacity:.5}),
    async(a,b,ctx)=>{
      assert.equal(a.original,b.original);
      assert.equal(a.images[0].opacity,.5);
      sameGeometry(a.paths,b.paths);
      const ops=(await ctx.view()).pages[0].renderOps;
      const image=ops.findIndex(o=>o.type==='drawImage');
      assert.ok(image>=0 && ops[image+1].type==='restore');
    },{capture:imageState}),
  graphic(10,panel,byForm('transformFormInstance',1,{pageTransform:[1,0,0,1,5,-3]}),(a,b)=>{
    const moved=b.forms.map((item,i)=>i===1?shift(item,5,-3):item);
    sameGeometry(a.forms,moved);
    // The Badge's own bounding clip follows the Badge. Its parent
    // Panel still clips the moved child at the original location.
    const badge=b.paths[1];
    sameGeometry(a.paths,b.paths.with(1,{...shift(badge,5,-3),
      clips:[badge.clips[0],shift(badge.clips[1],5,-3)]}));
    assert.deepEqual(source(a).slice(2),source(b).slice(2));
    assert.notEqual(source(a)[0],source(b)[0]);
  },{reject:async(_,ctx)=>{
    const command=await byForm('transformFormInstance',1,{pageTransform:[1,0,0,1,5,-3]})(null,ctx);
    const changed=structuredClone(command);
    changed.target.formPath.calls[0].formName='Wrong';
    const stale=structuredClone(command);
    stale.target.formPath.calls[0].revision++;
    const singular={...command,pageTransform:[1,0,1,0,0,0]};
    return [[changed,/stale|路径/],[stale,/调用路径/],[singular,/矩阵/]];
  }}),
  graphic(12,80,byPath('transformVectorShape',0,{pageTransform:[1,0,.2,1,0,0]}),(a,b)=>{
    assert.deepEqual(a.paths[0].points,b.paths[0].points);
    assert.deepEqual(a.paths[0].matrix,[1,0,.2,1,24.4,12]);
  }),
  graphic(13,panel,triangle,(a,b)=>{
    assert.equal(a.forms.length,b.forms.length+1);
    const added=a.forms.at(-1);
    assert.equal(added.source.reusableShape,'triangle');
    assert.deepEqual(added.matrix,[1,0,0,1,42,34]);
    assert.deepEqual(a.colors.at(-1),triangle.fillColor);
    sameGeometry(a.forms.slice(0,-1),b.forms);
  }),
  graphic(14,80,shape,(a,b)=>{
    assert.equal(a.paths.length,b.paths.length+1);
    assert.equal(a.paths.at(-1).points.at(-1),3);
    assert.equal(a.paths.at(-1).fill,'nonzero');
    assert.deepEqual(a.colors.at(-1),shape.fillColor);
    sameGeometry(a.paths.slice(0,-1),b.paths);
  }),
  graphic(15,panel,byForm('deleteFormInstance',0),(a,b)=>{
    assert.deepEqual(source(a),source(b).slice(2));
    sameGeometry(a.paths,b.paths.slice(2));
  }),
  graphic(16,71,byPath('deleteVectorPath',1),(a,b)=>{
    sameGeometry(a.paths,b.paths.toSpliced(1,1));
    assert.deepEqual(a.colors,b.colors);
  }),
  graphic(17,panel,detach,shared,{
    followup:ctx=>byForm('setFormInstanceFill',0,{fillColor:rgb})(null,ctx),
    verifyFollowup:a=>{assert.deepEqual(a.colors[0],rgb);assert.notDeepEqual(a.colors[2],rgb)}}),
  graphic(18,80,(_,ctx)=>group(ctx,'groupVectorShapes'),(a,b)=>{
    sameGeometry(a.paths,b.paths);
    assert.deepEqual(a.colors,b.colors);
    assert.equal(a.groups.length,1);
    assert.equal(a.groups[0].length,2);
  },{prepare:pair}),
  graphic(19,80,byPath('moveVectorShape',1,{dx:17,dy:-11}),(a,b)=>{
    sameGeometry(a.paths,[b.paths[0],{...b.paths[1],points:[0,52,41,1,112,41,1,82,74,3]},b.paths[2]]);
    assert.deepEqual(a.colors,b.colors);
  },{prepare:pair}),
  graphic(20,83,byPath('orderVectorShape',2,{order:'back'}),(a,b)=>{
    sameGeometry(a.paths,[b.paths[2],b.paths[0],b.paths[1],b.paths[3]]);
    assert.deepEqual(a.colors[0],shape.fillColor);
    assert.equal(a.paths[0].source.streamObjectNumber,b.paths[2].source.streamObjectNumber);
  },{prepare:pair}),
  graphic(21,panel,byForm('placeReusableForm',4,{x:162,y:34}),(a,b)=>{
    assert.deepEqual(source(a),[...source(b),source(b).at(-1)]);
    assert.deepEqual(a.forms.at(-1).matrix,[1,0,0,1,162,34]);
    sameGeometry(a.forms.slice(0,-1),b.forms);
  },{prepare:({apply})=>apply(triangle)}),
  graphic(22,panel,byForm('setFormInstanceFill',0,{fillColor:rgb}),(a,b)=>{
    assert.deepEqual(a.colors,[rgb,...b.colors.slice(1)]);
    sameGeometry(a.forms,b.forms);
    assert.deepEqual(source(a).slice(2),source(b).slice(2));
  },{prepare:async ctx=>ctx.apply(await detach(null,ctx))}),
  graphic(23,83,byPath('setVectorOutline',0,{strokeColor:[1,0,.5],strokeWidth:6,dash:[7,2],phase:1,lineCap:'round'}),(a,b)=>{
    const {stroke}=a.paths[0];
    assert.deepEqual([stroke.width,stroke.dash,stroke.phase,stroke.cap],[6,[7,2],1,'round']);
    // Filled subpaths are implicitly closed. Stroke must close both.
    assert.deepEqual(a.paths[0].points,[...b.paths[0].points.slice(0,12),3,...b.paths[0].points.slice(12),3]);
    sameGeometry(a.paths.slice(1),b.paths.slice(1));
  }),
  graphic(24,71,byPath('setVectorVertices',1,{points:vertices.with(2,186)}),(a,b)=>{
    sameGeometry(a.paths,b.paths.with(1,{...b.paths[1],points:b.paths[1].points.with(4,186)}));
  }),
  graphic(25,80,(_,ctx)=>group(ctx,'ungroupVectorShapes'),(a,b)=>{
    assert.equal(b.groups.length,1);assert.equal(a.groups.length,0);
    sameGeometry(a.paths,b.paths);
    assert.deepEqual(a.colors,b.colors);
    assert.equal(new Set(a.paths.map(p=>p.source.streamObjectNumber)).size,a.paths.length);
  },{prepare:async ctx=>{await pair(ctx);await ctx.apply(await group(ctx,'groupVectorShapes'))}}),
];
