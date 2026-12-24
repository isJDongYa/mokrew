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
import { dormantFixture } from './pptx-native-drawing-data.mjs';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync,zipSync } from 'fflate';

export function registerPptxAgentDrawingCases({scenario,cmd,batch,prepare,fromOriginal,text,fixtures,openNative}) {
  const slideId = '256';
  const shape = async (ctx,shapeId) => (await ctx.read({scope:'shape',slideId,shapeId})).shape;
  const effects = async ctx => (await ctx.read({scope:'timing',slideId})).animations.items;
  const page = ctx => ctx.d.ast().presentation.slides[0];
  const metadata=props=>cmd('setSlideMetadata',{slideId,shapeId:'7',...props});
  scenario('PC-196','design196',metadata({designElement:false,tagName:'documentRole',tagValue:'QA & reports'}),async ctx=>{
    const detail=(await shape(ctx,'7')).designMetadata;
    assert.equal(detail.classification,'hdr');
    assert.equal(detail.designElement,!ctx.changed);
    assert.equal(detail.tags.items[0].value,ctx.changed?'QA & reports':'calibrationHeading');
    await ctx.reject(metadata({tagName:'unknown',tagValue:'x'}),/design tag/iu);
    await ctx.reject(metadata({classification:'date'}),/classification/iu);
    return detail;
  });
  const order = slide => slide.elements.map(shape => shape.id);
  const original = (ctx,n) => fromOriginal(n,deck => deck.slides[0])(ctx.original);

  const switchProperty = (extension,operation='show')=>cmd('setDrawingExtension',{slideId,shapeId:'2',extension,operation});
  scenario('PC-194','07',batch(...['hiddenFill','hiddenLine','hiddenEffects','hiddenScene3d','hiddenSp3d']
    .map(key=>switchProperty(key))),async ctx=>{
    const target=(await ctx.read({scope:'shape',slideId,shapeId:'2',detail:true})).shape;
    const ext=target.drawingExtensions.items;
    assert.equal(ext.length,5);
    assert(ext.every(item=>item.visible===ctx.changed));
    assert.equal(target.fill.color,ctx.changed?'#20AB7D':undefined);
    assert.equal(target.line.width,ctx.changed?2:0);
    assert.equal(target.effects.items.length,ctx.changed?1:0);
    assert.equal(target.appearance3d?.format.material,ctx.changed?'metal':undefined);
    assert.equal(target.appearance3d?.scene.camera.preset,ctx.changed?'perspectiveFront':undefined);
    await ctx.reject(switchProperty('arbitrary'),/Missing or ambiguous/u);
    await ctx.reject(switchProperty('hiddenFill','remove'),/requires preservation/u);
    return [ext,target.fill,target.line,target.effects,target.appearance3d];
  },bytes=>dormantFixture(bytes));

  const themePath = 'ppt/slideMasters/theme/theme2.xml';
  const themeRelations = 'ppt/slideMasters/theme/_rels/theme2.xml.rels';
  const oldImage = 'ppt/media/image.png';
  const replacement = 'ppt/media/image5.png';
  const firstSlide = 'ppt/slides/slide1.xml';
  scenario('PC-085','23',bytes => cmd('replaceImage',{slideId,shapeId:'5',mimeType:'image/png',
    dataBase64:Buffer.from(unzipSync(bytes)[replacement]).toString('base64')}),async ctx => {
    const parts = unzipSync(ctx.original);
    const a = await shape(ctx,'5'), b = await shape(ctx,'6');
    const background = page(ctx).background;
    assert.equal(background.kind,'theme-reference');
    assert.equal(background.index,1001);
    assert.equal(background.fill.resourceId,oldImage);
    assert.equal(b.resourceId,oldImage);
    assert.equal(a.resourceId === b.resourceId,!ctx.changed);
    assert.deepEqual(await ctx.render({resource:oldImage}),Buffer.from(parts[oldImage]));
    assert.deepEqual(await ctx.render({resource:a.resourceId}),Buffer.from(parts[ctx.changed ? replacement : oldImage]));
    if (ctx.saved) {
      const saved = unzipSync(ctx.saved);
      for (const path of [themePath,themeRelations,oldImage]) assert.deepEqual(saved[path],parts[path]);
      assert.equal((await ctx.d.validateSchema({part:themePath})).invalidParts,0);
      assert.equal((await ctx.d.validateSchema({part:firstSlide})).invalidParts,0);
    }
    return [a.resourceId,b.resourceId,background.fill.resourceId];
  },bytes => {
    const parts = unzipSync(bytes);
    const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const background = '<a:blipFill><a:blip xmlns:r="'+relationships+'" r:embed="rIdThemeImage"/>'
      + '<a:stretch><a:fillRect/></a:stretch></a:blipFill>';
    parts[themePath] = Buffer.from(Buffer.from(parts[themePath]).toString()
      .replace(/<a:bgFillStyleLst><a:solidFill>.*?<\/a:solidFill>/u,'<a:bgFillStyleLst>'+background));
    // The source deck puts hlinkClick after extLst. Keep the link and
    // normalise the authored order in this test copy before schema checks.
    parts[firstSlide] = Buffer.from(Buffer.from(parts[firstSlide]).toString()
      .replace(/(<p:cNvPr id="5"[^>]*>)(<a:extLst>.*?<\/a:extLst>)(<a:hlinkClick[^>]*>)/u,'$1$3$2')
      .replace(/<p:bg>.*?<\/p:bg>/u,'<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'));
    parts[themeRelations] = Buffer.from('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rIdThemeImage" Type="'+relationships+'/image" Target="../../media/image.png"/></Relationships>');
    return Buffer.from(zipSync(parts));
  });

  for (const [index,operation,shapeIds] of [[0,'union',['5','4']],[1,'intersect',['4','5']]]) {
    const merge = (slideId,operation,shapeIds) => cmd('mergeShapes',{slideId,operation,shapeIds});
    scenario('PC-112-'+operation,'64',fromOriginal('64',deck => merge(deck.slides[index].id,operation,shapeIds)),async ctx => {
      const deck = ctx.d.ast().presentation;
      const base = fromOriginal('64',input => input.slides[index])(ctx.original);
      const live = deck.slides[index];
      const query = shapeId => ctx.read({scope:'shape',slideId:live.id,shapeId,...(ctx.changed ? {pathIndex:0} : {}),limit:100});
      const [retained,removed] = shapeIds;
      const before = base.elements.find(s => s.id === retained);
      const after = live.elements.find(s => s.id === retained);
      assert.deepEqual(order(live),order(base).filter(id => !ctx.changed || id !== removed));
      assert.equal(after.name,before.name);
      assert.deepEqual(after.fill,before.fill);
      assert.deepEqual(after.line,before.line);
      assert.equal(after.meta.nodeId,before.meta.nodeId);
      const item = (await query(retained)).shape;
      if (ctx.changed) {
        await assert.rejects(() => query(removed));
        assert.equal(item.geometry.kind,'custom');
        const path = after.geometry.paths[0];
        assert.equal(item.geometry.path.steps.total,path.commands.length);
        assert.ok(path.commands.some(step => ['quadBezTo','cubicBezTo'].includes(step.kind)));
        assert.equal(after.bounds.width > before.bounds.width,operation === 'union');
      } else {
        assert.ok((await query(removed)).shape);
      }
      await ctx.reject(merge(deck.slides[3].id,'intersect',['4','5']),/nonempty area/u);
      if (ctx.saved) assert.equal((await ctx.d.validateSchema({part:live.partPath})).invalidParts,0);
      return [order(live),after.bounds,ctx.changed ? item.geometry.kind : after.preset,ctx.changed ? after.geometry.paths[0].d : null];
    });
  }

  scenario('PC-105','e518',cmd('deleteShape',{slideId,shapeId:'4'}),async ctx => {
    const connector = await shape(ctx,'9');
    assert.deepEqual(connector.endConnection,{shapeId:'6',index:1});
    assert.equal(connector.startConnection?.shapeId,ctx.changed ? undefined : '4');
    const ids = (await effects(ctx)).map(a => a.id);
    assert.deepEqual(ids,ctx.changed ? ['10','12'] : ['2','4','10','12','17']);
    if (ctx.changed) await assert.rejects(() => shape(ctx,'4'));
    if (ctx.saved) {
      const parts = unzipSync(ctx.saved);
      const xml = Buffer.from(parts['ppt/slides/slide1.xml']).toString();
      assert.doesNotMatch(xml,/<a:stCxn\b[^>]*\bid="4"|<p:spTgt\b[^>]*\bspid="4"|<p:tn\b/u);
      const media = page(ctx).elements.find(item => item.id === '10').fill.partPath;
      assert.deepEqual(parts[media],unzipSync(ctx.original)[media]);
    }
    return [ids,connector.startConnection,connector.endConnection];
  });

  const image = {slideId,shapeId:'5'};
  scenario('PC-107','23',cmd('duplicateShape',{...image,name:'Gauge copy'}),async ctx => {
    const before = order(original(ctx,'23')), ids = order(page(ctx));
    const live = await shape(ctx,'5');
    const other = await shape(ctx,'6');
    assert.equal(live.resourceId,other.resourceId);
    assert.deepEqual(ids.filter(id => before.includes(id)),before);
    assert.equal(ids.length,before.length + Number(ctx.changed));
    if (ctx.changed) {
      const copyId = ids[ids.indexOf('5')+1];
      assert.ok(!before.includes(copyId));
      const copy = await shape(ctx,copyId);
      assert.equal(copy.name,'Gauge copy');
      assert.equal(copy.resourceId,live.resourceId);
      assert.deepEqual(await ctx.render({resource:copy.resourceId}),Buffer.from(unzipSync(ctx.original)[live.resourceId]));
    }
    return ids;
  });

  for (const both of [true,false]) {
    scenario(both ? 'PC-108-internal' : 'PC-108-external','19',cmd('duplicateShapes',{slideId,
      shapeIds:both ? ['8','4','5'] : ['8','4'],dx:150000,dy:210000}),async ctx => {
      const old = order(original(ctx,'19')), ids = order(page(ctx));
      const extra = ids.filter(id => !old.includes(id));
      assert.equal(extra.length,ctx.changed ? (both ? 3 : 2) : 0);
      assert.equal((await shape(ctx,'8')).endConnection.shapeId,'5');
      const animation = (await effects(ctx)).map(a => [a.targetShapeId,a.triggerShapeId]);
      assert.ok(animation.some(([to,from]) => from === '4' && to === '5'));
      if (ctx.changed) {
        const path = await shape(ctx,extra.at(-1));
        assert.deepEqual(path.startConnection,{shapeId:extra[0],index:1});
        assert.deepEqual(path.endConnection,{shapeId:both ? extra[1] : '5',index:3});
        assert.equal(animation.some(([to,from]) => from === extra[0] && to === extra[1]),both);
      }
      return [ids,animation];
    });
  }

  const alt = cmd('setShapeAltText',{...image,description:'Calibration label'});
  for (const decorative of [true,false]) {
    const command = decorative ? cmd('setShapeDecorative',{...image,decorative:true}) : alt;
    scenario(decorative ? 'PC-125' : 'PC-124','23',command,async ctx => {
      const picture = await shape(ctx,'5');
      const native = page(ctx).elements.find(item => item.id === '5');
      assert.equal(picture.description,decorative || ctx.changed ? 'Calibration label' : 'Installed inspection plate with a handoff link');
      assert.equal(picture.name,'Gauge original');
      assert.equal(!!native.decorative,decorative && ctx.changed);
      assert.equal(!!picture.decorative,!!native.decorative);
      return [picture.description,picture.name,!!native.decorative];
    },decorative ? prepare('23',alt) : undefined);
  }

  scenario('PC-127','07',cmd('setShapeHidden',{slideId,shapeId:'2',hidden:true}),async ctx => {
    const view = await shape(ctx,'2');
    const native = ctx.d.preview().presentation.slides[0].elements.find(item => item.id === '2');
    assert.equal(!!native.hidden,ctx.changed);
    assert.equal(!!view.hidden,ctx.changed);
    assert.equal(view.text,'Editable station table');
    return (await ctx.render({page:1,width:400})).sha256;
  });

  for (const key of ['noMove','noResize','noTextEdit']) {
    const selected = {slideId,shapeId:'2'};
    scenario('PC-128-' + key,'07',cmd('setShapeLocks',{...selected,locks:{[key]:true}}),async ctx => {
      const item = await shape(ctx,'2');
      const edit = key === 'noTextEdit' ? cmd('setShapeText',{...selected,paragraphs:text('Locked')}) :
        cmd('setShapeTransform',{...selected,bounds:{...item.bounds,
          ...(key === 'noMove' ? {x:item.bounds.x+50000} : {width:item.bounds.width+50000})}});
      assert.equal(!!item.locks?.[key],ctx.changed);
      if (ctx.changed) await ctx.reject(edit);
      else assert.equal(ctx.d.preflight(edit).changed,true);
      return [item.text,item.bounds,item.locks];
    });
  }

  scenario('PC-129','19',cmd('setShapeName',{slideId,shapeId:'4',name:'Transfer destination'}),async ctx => {
    const first = await shape(ctx,'4');
    const next = await shape(ctx,'5');
    assert.equal(first.name === next.name,ctx.changed);
    assert.notEqual(first.nodeId,next.nodeId);
    assert.ok((await effects(ctx)).some(a => a.triggerShapeId === '4' && a.targetShapeId === '5'));
    return [first.name,next.name,first.nodeId,next.nodeId];
  });

  const copied = () => {
    const file = join(fixtures,'pptx-19-object-clipboard-and-trigger.pptx');
    const source = openNative(file,readFileSync(file));
    try {
      const [slide] = source.ast().presentation.slides;
      const names = ['Transfer trigger','Transfer destination','Transfer path','Transfer diagram'];
      const shapes = names.map(name => slide.elements.find(element => element.name === name));
      const snapshot = source.preview({view:'shape-clipboard',slideId:slide.id,shapeIds:shapes.map(shape => shape.id)});
      assert.ok(snapshot.hasTiming);
      return {...snapshot,bytes:source.readPreviewResource(shapes[3].resourceId).bytes};
    } finally { source.close(); }
  };
  scenario('PC-115','18',fromOriginal('18',deck => {
    const paste = cmd('pasteShapes',{slideId:deck.slides[1].id,sameDocument:false,dataBase64:copied().dataBase64});
    return batch(paste,paste);
  }),async ctx => {
    const [neighbor,live] = ctx.d.ast().presentation.slides;
    const initial = fromOriginal('18',deck => deck.slides[1])(ctx.original);
    const targets = live.elements.slice(initial.elements.length);
    assert.equal(targets.length,ctx.changed ? 8 : 0);
    assert.equal(new Set(order(live)).size,live.elements.length);
    assert.deepEqual(order(live).slice(0,initial.elements.length),order(initial));
    if (!ctx.changed) return [];
    const slideId = live.id;
    const cues = (await ctx.read({scope:'timing',slideId})).animations.items;
    const bytes = copied().bytes;
    for (const group of [targets.slice(0,4),targets.slice(4)]) {
      const items = await Promise.all(group.map(({id}) => ctx.read({scope:'shape',slideId,shapeId:id})));
      const [trigger,target,line,image] = items.map(item => item.shape);
      assert.deepEqual(line.startConnection,{shapeId:trigger.shapeId,index:1});
      assert.deepEqual(line.endConnection,{shapeId:target.shapeId,index:3});
      assert.equal(image.clickAction.target,'https://example.org/dispatch');
      assert.deepEqual(await ctx.render({resource:image.resourceId}),bytes);
      const cue = cues.find(item => item.targetShapeId === target.shapeId);
      assert.equal(cue.triggerShapeId,trigger.shapeId);
      assert.equal(cue.durationMs,725);
      assert.equal(cue.delayMs,150);
    }
    assert.notEqual(targets[3].resourceId,targets[7].resourceId);
    if (ctx.saved) {
      const parts = unzipSync(ctx.saved);
      assert.deepEqual(parts[neighbor.partPath],unzipSync(ctx.original)[neighbor.partPath]);
      assert.equal((await ctx.d.validateSchema({part:live.partPath})).invalidParts,0);
    }
    return targets.map(item => [item.id,item.name,item.resourceId]);
  });

  const assets = [
    ['pptx-80-background-inspection.png','image/png',520,360],
    ['pptx-80-aerial-photo.jpg','image/jpeg',1800,1012],
  ];
  scenario('PC-142','80',() => cmd('importPictureSlides',{slideId:'258',images:assets.map(([name,mimeType]) =>
    ({name,mimeType,dataBase64:readFileSync(join(fixtures,name)).toString('base64')}))}),async ctx => {
    const {slides,slideSize} = ctx.d.ast().presentation;
    const order = (await ctx.read({scope:'slides'})).slides.items.map(s => s.slideId);
    assert.deepEqual(order,ctx.changed ? ['256','257','258','260','261','259'] : ['256','257','258','259']);
    if (ctx.changed) for (const [i,[name,mime,w,h]] of assets.entries()) {
      const slide = slides[i+3];
      assert.equal(slide.name,name);
      assert.equal(slide.elements.length,1);
      const picture = slide.elements[0];
      const image = (await ctx.read({scope:'shape',slideId:slide.id,shapeId:picture.id})).shape;
      const {x,y,width,height} = image.bounds;
      assert.equal(picture.mimeType,mime);
      assert.ok(Math.abs(width / height - w / h) < 0.00001);
      assert.ok(Math.abs(2*x + width - slideSize.width) < 2);
      assert.ok(Math.abs(2*y + height - slideSize.height) < 2);
      assert.deepEqual(image.crop,{left:0,top:0,right:0,bottom:0});
      assert.deepEqual(await ctx.render({resource:image.resourceId}),readFileSync(join(fixtures,name)));
    }
    const [a,b] = ctx.command.images;
    await ctx.reject({...ctx.command,images:[a,{...b,dataBase64:'AA=='}]});
    return order;
  });

  const detail=async(ctx,shapeId,options={})=>(await ctx.read({scope:'shape',slideId,shapeId,detail:true,...options})).shape;
  const model=(ctx,id)=>page(ctx).elements.find(s=>s.id===id);
  const schema=async ctx=>{
    if(ctx.saved)assert.equal((await ctx.d.validateSchema({part:page(ctx).partPath})).invalidParts,0);
  };
  const startConnection={shapeId:'6',index:1},endConnection={shapeId:'5',index:1};
  const attach=cmd('setConnectorConnections',{slideId,shapeId:'8',startConnection});
  const connect=cmd('addConnector',{slideId,shapeId:'136',name:'Anchors',preset:'straightConnector1',
    bounds:{x:4670000,y:2590000,width:6020000,height:1020000},flipHorizontal:true,flipVertical:true,
    startConnection,endConnection});
  const moveTarget=cmd('setShapeTransform',{slideId,shapeId:'6',
    bounds:{x:8550000,y:1870000,width:3030000,height:2040000}});
  for(const add of [false,true])scenario(add?'PC-100':'PC-119','43',add?batch(connect,moveTarget):attach,async ctx=>{
    const id=add?'136':'8';
    const target=await detail(ctx,'6');
    assert.equal(target.bounds.x,ctx.changed&&add?8550000:8170000);
    const invalid={...(add?connect:attach),shapeId:add?'137':'8'};
    await ctx.reject({...invalid,startConnection:{shapeId:'6',index:999}},/valid connection site/u);
    await ctx.reject(batch(cmd('deleteShape',{slideId,shapeId:'6'}),invalid),/valid connection site|shape was not found/u);
    if(add&&!ctx.changed){
      await assert.rejects(()=>detail(ctx,id));
      return null;
    }
    const line=await detail(ctx,id);
    assert.deepEqual(line.startConnection,ctx.changed?startConnection:{shapeId:'4',index:0});
    assert.deepEqual(line.endConnection,endConnection);
    if(ctx.changed){
      const {x,y,width,height}=line.bounds;
      for(const [ref,first] of [[startConnection,true],[endConnection,false]]){
        const node=model(ctx,ref.shapeId),site=node.geometry.connections[ref.index];
        const px=x+(first===line.flipHorizontal?width:0),py=y+(first===line.flipVertical?height:0);
        assert.ok(Math.abs(px-node.bounds.x-site.x)<=1&&Math.abs(py-node.bounds.y-site.y)<=1);
      }
    }
    assert.deepEqual(model(ctx,id).endConnection,line.endConnection);
    await schema(ctx);
    return [line.startConnection,line.endConnection,line.bounds,target.bounds];
  });

  const rect={slideId,shapeId:'136',bounds:{x:250000,y:140000,width:2380000,height:3100000}};
  const newRect=cmd('addShape',{...rect,name:'Adjustable corner',preset:'roundRect',fill:{color:'#318282'}});
  for(const adj of [null,0,50000]) {
    const create=adj===null;
    const shapeId=create?'136':'5';
    const update=adj=>cmd('setShapeAdjustment',{slideId,shapeId,handle:0,values:{adj}});
    scenario(create?'PC-102':'PC-123-'+adj,'43',create?newRect:update(adj),async ctx=>{
      if(create&&!ctx.changed){
        await assert.rejects(()=>detail(ctx,shapeId));
        return null;
      }
      const item=await detail(ctx,shapeId);
      const {geometry}=model(ctx,shapeId);
      const value=ctx.changed&&!create?adj:16667;
      assert.equal(item.geometry.preset,'roundRect');
      assert.equal(item.nodeId,'pptx:shape:256:'+shapeId);
      assert.deepEqual(item.geometry.handles.items[0].axes,[{axis:'x',name:'adj',min:0,max:50000,current:value}]);
      assert.equal(geometry.paths.length,1);
      const path=geometry.paths[0].d;
      assert.match(path,/^M.*Z$/u);
      assert.doesNotMatch(path,/NaN|Infinity/u);
      if(create){
        assert.equal(item.name,newRect.name);
        assert.deepEqual(item.bounds,rect.bounds);
        assert.equal(ctx.d.preflight(update(50000)).changed,true);
      } else {
        const initial=original(ctx,'43').elements.find(s=>s.id===shapeId);
        assert.equal(path!==initial.geometry.paths[0].d,ctx.changed);
        assert.deepEqual(item.bounds,initial.bounds);
      }
      await ctx.reject(update(-1),/native shape adjustment range/u);
      await ctx.reject(update(50001),/native shape adjustment range/u);
      await schema(ctx);
      return [item.nodeId,item.bounds,value,path];
    });
  }
  const paragraph='多段文本检查自动换行，末尾也应当可见。';
  const properties={leftInset:12,rightInset:8,topInset:4,bottomInset:6,wrap:'square'};
  scenario('PC-103','43',batch(cmd('addTextShape',{...rect,name:'Paragraphs',paragraphs:[
    {alignment:'left',runs:[{text:paragraph,bold:true,fontSize:16}]},{alignment:'right',runs:[{text:'Second',fontSize:14}]}]}),
    cmd('setTextBoxProperties',{slideId,shapeId:rect.shapeId,properties})),async ctx=>{
    if(!ctx.changed){await assert.rejects(()=>detail(ctx,rect.shapeId));return null}
    const item=await detail(ctx,rect.shapeId);
    assert.equal(item.paragraphCount,2);
    assert.equal(item.text,paragraph+'\nSecond');
    const box=(await ctx.read({scope:'layout',slideId,shapeId:rect.shapeId,snapshot:ctx.snapshot})).boxes.items[0];
    assert.ok(box.lineCount>2);
    assert.equal(box.lines[0].bounds.x,rect.bounds.x+12*12700);
    const text=model(ctx,rect.shapeId).textBody;
    assert.deepEqual(text.paragraphs.map(p=>p.alignment),['left','right']);
    for(const [name,v] of Object.entries(properties))assert.equal(text.properties[name],v);
    assert.equal(text.paragraphs[0].runs[0].bold,true);
    await schema(ctx);
    return [item.nodeId,item.text,text.properties,box.lineCount,box.overflow];
  });
  const curve={slideId,shapeId:'4',path:0,step:1,point:0,x:33000};
  for(const combined of [false,true]){
    const move=cmd('editShapePath',{...curve,action:'move'});
    const expanded=batch(move,{...move,path:1,step:0,x:23000,y:41000});
    scenario(combined?'PC-109':'PC-130','43',combined?expanded:cmd('setShapePathPoint',curve),async ctx=>{
      const originalShape=original(ctx,'43').elements.find(s=>s.id==='4');
      const paths=structuredClone(originalShape.geometry.source.paths);
      if(ctx.changed) {
        paths[0].commands[1].points[0].x='33000';
        if(combined)paths[1].commands[0].points[0]={x:'23000',y:'41000'};
      }
      assert.deepEqual(model(ctx,'4').geometry.source.paths,paths);
      for(const [pathIndex,expected] of paths.entries()){
        const item=await detail(ctx,'4',{pathIndex,limit:100});
        const {path}=item.geometry;
        assert.deepEqual(model(ctx,'4').fill,originalShape.fill);
        assert.equal(path.fill,pathIndex?'none':undefined);
        assert.equal(path.steps.items.at(-1).kind,pathIndex?'arcTo':'close');
        assert.deepEqual(path.steps.items.map(step=>step.points.map(({x,y})=>({x,y}))),expected.commands.map(c=>c.points));
      }
      await ctx.reject({...move,point:3},/path point|control point/u);
      await schema(ctx);
      return paths;
    });
  }

  const passage='文字缩小检验 Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. end';
  const fixed={x:200000,y:100000,width:2880000,height:1230000};
  const paragraphShape={slideId,shapeId:'136'};
  const textBox=settings=>cmd('setTextBoxProperties',{...paragraphShape,properties:settings});
  const copy=text=>[{runs:[{text,fontSize:18}]}];
  const clip={leftInset:12,topInset:8,rightInset:10,bottomInset:7,columns:2,columnSpacing:7,wrap:'square',
    overflow:'none',verticalOverflow:'clip',horizontalOverflow:'clip'};
  for(const length of [0,82,134]){
    const shrink=length!==0;
    const source=shrink?'文字缩小检验':passage;
    const change=shrink?cmd('setShapeText',{...paragraphShape,paragraphs:copy(passage.slice(0,length))}):textBox({wrap:'none'});
    const start={...clip,...(shrink?{overflow:'text-autofit',lineSpaceReduction:10}:{})};
    scenario(shrink?'PL-12-'+length:'PL-14','07',change,async ctx=>{
      const expected=shrink&&ctx.changed?passage.slice(0,length):source;
      const {properties,paragraphs}=await ctx.read({scope:'text',...paragraphShape,detail:true});
      const {lines,lineCount,scale,lineSpaceReduction,overflow,columns,fonts,clippedRanges}=(
        await ctx.read({scope:'layout',snapshot:ctx.snapshot,...paragraphShape})).boxes.items[0];
      assert.equal(paragraphs.items[0].text,expected);
      assert.equal(paragraphs.items[0].runs.items[0].fontSize,18);
      assert.equal(properties.wrap,!shrink&&ctx.changed?'none':'square');
      assert.deepEqual((await detail(ctx,'136')).bounds,fixed);
      assert.ok(fonts.length>0&&fonts.every(f=>f.originalSize===18&&Math.abs(f.size-18*scale)<.01));
      assert.equal(columns,2);
      assert.equal(lines[0].bounds.x,fixed.x+12*12700);
      assert.equal(lines[0].bounds.y,fixed.y+8*12700);
      assert.equal(lines.at(-1).end,expected.length);
      if(shrink) {
        assert.equal(lineSpaceReduction,10);
        assert.equal(scale<1,ctx.changed);
        assert.equal(overflow.x+overflow.y,0);
        assert.deepEqual(clippedRanges,[]);
        const last=lines.at(-1).bounds;
        assert.ok(last.y+last.height<=fixed.y+fixed.height-7*12700+1);
        if(ctx.changed)assert.ok(lines[1].bounds.y-lines[0].bounds.y<lines[0].bounds.height);
      } else {
        assert.equal(scale,1);
        assert.equal(lineCount===1,ctx.changed);
        assert.equal(lines.at(-1).column,ctx.changed?0:1);
        assert.equal(overflow.y>0,!ctx.changed);
        assert.equal(overflow.x>0,ctx.changed);
        assert.equal(clippedRanges.length,1);
        assert.ok(clippedRanges[0].start>0&&clippedRanges[0].start<expected.length-4);
        assert.equal(clippedRanges[0].end,expected.length);
      }
      await ctx.reject(textBox({wrap:'tight'}),/Unsupported PPTX wrap/u);
      await schema(ctx);
      return [expected,properties.wrap,lineCount,scale,lineSpaceReduction,lines.at(-1),clippedRanges,overflow];
    },prepare('07',batch(cmd('addTextShape',{...paragraphShape,bounds:fixed,paragraphs:copy(source)}),textBox(start))));
  }

  const paintReset=reset=>cmd('setShapeStyle',{slideId,shapeId:'3',reset});
  for (const [reset,prior] of [['line',[]],['fill',['line']],['theme',['line','fill']],['theme',[]]]) {
    const key=reset==='theme'&&!prior.length?'local':reset;
    scenario('PC-132-'+key,'17',paintReset(reset),async ctx=>{
      const {shape:art}=await ctx.read({scope:'shape',slideId,shapeId:'3',detail:true});
      const cleared=new Set([...prior,...(ctx.changed?[reset]:[])]);
      const base=cleared.has('theme');
      const line=cleared.has('line'),fill=cleared.has('fill');
      assert.equal(art.line?.kind,line?base?undefined:'solid':'none');
      assert.equal(art.fill?.kind,fill?base?undefined:'gradient':'solid');
      if (!fill) assert.equal(art.fill.color,'#2B7798');
      else if(!base) assert.deepEqual(art.fill.stops.map(s=>s.color),['#FFFFFF','#A7C0DE']);
      if(line&&!base) assert.deepEqual([art.line.width,art.line.color],[.75,'#4B7BB4']);
      await ctx.reject(paintReset('invalid'),/choose just one shape style reset/iu);
      if(ctx.saved) {
        const xml=Buffer.from(unzipSync(ctx.saved)['ppt/slides/slide1.xml']).toString();
        const rect=xml.split('<p:cNvPr id="3"')[1].split('</p:sp>')[0];
        assert.equal(rect.includes('<p:style>'),!base);
        assert.equal(rect.includes('<a:solidFill>'),!fill);
        assert.equal(rect.includes('<a:ln>'),!line);
        assert.ok(!rect.includes('<a:gradFill'));
        assert.equal((await ctx.d.validateSchema({part:'ppt/slides/slide1.xml'})).issues.length,0);
      }
      assert.equal(Boolean(art.hasThemeStyle),!base);
      return [art.fill,art.line,art.hasThemeStyle];
    },prior.length?prepare('17',batch(...prior.map(paintReset))):undefined);
  }

  const vertical={vertical:'east-asian-vertical',overflow:'text-autofit',topInset:8,bottomInset:11,leftInset:12,rightInset:15,
    horizontalOverflow:'clip',verticalOverflow:'clip',wrap:'square',fontScale:70,lineSpaceReduction:12};
  for(const crowded of [false,true]) scenario(crowded?'PC-182-clip':'PC-182-fit','07',textBox(vertical),async ctx=>{
    const {properties,paragraphs}=await ctx.read({scope:'text',...paragraphShape,detail:true});
    const {lines,lineCount,scale,clippedRanges,overflow,initialScale,authoredFit,fitProbes,fitExhausted}=(
      await ctx.read({scope:'layout',snapshot:ctx.snapshot,...paragraphShape,detail:true})).boxes.items[0];
    assert.equal(paragraphs.items[0].text,passage);
    if(ctx.changed){
      for(const [name,value] of Object.entries(vertical)) assert.equal(properties[name],value,name);
      assert.deepEqual(authoredFit, { fontScale: 70, lineSpaceReduction: 12 });
      assert.equal(initialScale, .7);
      assert.equal(fitExhausted, crowded);
      const rightEdge=200000+(crowded?252200:fixed.width)-vertical.topInset*12700;
      assert.equal(lines[0].bounds.x+lines[0].bounds.width,rightEdge);
      assert.equal(lines[0].bounds.y,100000+vertical.leftInset*12700);
      for(const [i,line] of lines.entries()){
        const [a,b]=line.baseline;
        assert.equal(a.x,b.x);
        assert.ok(a.y<b.y);
        if(i) assert.ok(line.bounds.x<lines[i-1].bounds.x);
      }
      if(crowded){
        assert.equal(scale,.01);
        assert.equal(overflow.y,200000+vertical.bottomInset*12700-lines[0].bounds.x);
        assert.ok(overflow.y>0);
        assert.deepEqual(clippedRanges,[{start:0,end:passage.length}]);
      } else {
        assert.ok(lineCount>5);
        // Keep the authored 70% and independently check the measured limit in the current font environment.
        const best = Math.max(...fitProbes.filter(probe => probe.fits).map(probe => probe.scale));
        const next = Math.min(...fitProbes.filter(probe => !probe.fits && probe.scale > best).map(probe => probe.scale));
        assert.equal(scale, best);
        assert.ok(best > initialScale && best < 1 && next - best <= 1e-4, JSON.stringify(fitProbes));
        assert.deepEqual(clippedRanges,[]);
        assert.deepEqual(overflow,{x:0,y:0});
      }
    }
    await schema(ctx);
    return [lineCount,scale,overflow,clippedRanges];
  },prepare('07',cmd('addTextShape',{...paragraphShape,bounds:crowded?{...fixed,width:252200}:fixed,paragraphs:copy(passage)})));

  const hash = bytes => createHash('sha256').update(bytes).digest('hex');
  scenario('PC-099','26',async (bytes,call)=>{
    const {createCanvas,loadImage} = await import('@napi-rs/canvas');
    const resourceId = fromOriginal('26',deck=>deck.slides[0].elements.find(e=>e.id==='6').pictureSources.vector.resourceId)(bytes);
    const input={slideId,shapeId:'6',resourceId,sourceHash:hash(unzipSync(bytes)[resourceId]),
      paint:{channel:'fill',color:'#224466'},targets:[17]};
    const {content:paint}=await call('preview',{view:'svg-paint',...input});
    const svg=Buffer.from(paint.svgBase64,'base64');
    assert.equal(hash(svg),paint.hash);
    const icon=await loadImage(svg);
    const canvas=createCanvas(icon.width*3,icon.height*3);
    const context=canvas.getContext('2d');
    context.drawImage(icon,0,0,canvas.width,canvas.height);
    const pixels=context.getImageData(0,0,canvas.width,canvas.height).data;
    let count=0;
    for(let i=0;i<pixels.length;i+=4)if(pixels[i]===34&&pixels[i+1]===68&&pixels[i+2]===102&&pixels[i+3]===255)count++;
    assert.ok(count>200000);
    return cmd('setSvgPaint',{...input,paintedHash:paint.hash,mimeType:'image/png',
      dataBase64:canvas.toBuffer('image/png').toString('base64')});
  },async ctx=>{
    const [icon,sibling]=await Promise.all(['6','9'].map(id=>shape(ctx,id)));
    const pair=async item=>{
      const [svg,png]=await Promise.all([item.pictureSources.vector.resourceId,item.resourceId].map(resource=>ctx.render({resource})));
      return [hash(svg),hash(png)];
    };
    const original=unzipSync(ctx.original);
    const old=[ctx.command.sourceHash,hash(original[sibling.resourceId])];
    const current=await pair(icon);
    assert.deepEqual(await pair(sibling),old);
    assert.deepEqual(current,ctx.changed?[ctx.command.paintedHash,hash(Buffer.from(ctx.command.dataBase64,'base64'))]:old);
    await ctx.reject({...ctx.command,resourceId:icon.pictureSources.vector.resourceId,sourceHash:'stale'},/changed/u);
    return [icon.pictureSources.vector.resourceId,icon.resourceId,...current];
  });

  const target={slideId:'257',shapeId:'4'};
  const picture=fill=>cmd('setShapePictureFill',{...target,fill});
  const addFill=bytes=>prepare('73',picture({mode:'stretch',mimeType:'image/png',
    dataBase64:readFileSync(join(fixtures,'pptx-73-shape-picture-fill-source.png')).toString('base64')}))(bytes);
  const crop=picture({crop:{left:17.5,right:10,bottom:6}});
  const fade=picture({transparency:37.5});
  const remove=cmd('setShapeStyle',{...target,fill:null});
  for(const [id,command,prior] of [['crop',crop,[]],['fade',fade,[crop]],['clear',remove,[crop,fade]]]){
    scenario('PC-131-'+id,'73',command,async ctx=>{
      const baseline=fromOriginal('73',deck=>deck.slides[1].elements.find(e=>e.id==='4').fill)(ctx.original);
      const {fill}=(await ctx.read({scope:'shape',...target,detail:true})).shape;
      if(ctx.changed&&id==='clear'){
        assert.equal(fill.kind,'none');
        if(ctx.saved) {
          const parts=unzipSync(ctx.saved);
          assert.equal(parts[baseline.resourceId],undefined);
          const rel=Buffer.from(parts['ppt/slides/_rels/slide2.xml.rels']).toString();
          assert.ok(!rel.includes('Id="'+baseline.relationshipId+'"'));
        }
        return [fill.kind];
      }
      assert.equal(fill.resourceId,baseline.resourceId);
      assert.deepEqual(fill.sourceBounds,id==='crop'&&!ctx.changed ? {l:0,r:0,t:0,b:0} : {l:17.5,r:10,t:0,b:6});
      assert.equal(fill.transparency,id==='clear'||id==='fade'&&ctx.changed ? 37.5:undefined);
      assert.deepEqual(Buffer.from(await ctx.render({resource:fill.resourceId})),Buffer.from(unzipSync(ctx.original)[baseline.resourceId]));
      await ctx.reject(picture({transparency:100.1}),/percentages/u);
      await ctx.reject(picture({crop:{top:80,bottom:20}}),/whole image/u);
      return [fill.mode,fill.resourceId,fill.sourceBounds,fill.transparency];
    },bytes=>prior.reduce((file,step)=>prepare('73',step)(file),addFill(bytes)));
  }

  const camera = (fieldOfView,shapeId='87')=>cmd('setObject3d',{slideId,shapeId,aspect:'modelCamera',settings:{fieldOfView}});
  scenario('PC-120','81',camera(63.25),async ctx=>{
    const select = async id=>(await ctx.read({scope:'model3d',page:1,shapeId:id})).models.items[0];
    const native = await select('77'), external = await select('78');
    const [source,linked] = original(ctx,'81').models3d;
    assert.deepEqual(native,await select('87'));
    assert.deepEqual(external,await select('88'));
    assert.deepEqual(external.display,JSON.parse(JSON.stringify(linked.display)));
    assert.equal(native.primaryDrawingId,'77');
    assert.equal(native.drawingId,'87');
    const operation=async shapeId=>(await ctx.read({scope:'capabilities',page:1,shapeId})).capabilities.operations
      .find(item=>item.command==='presentation.setObject3d');
    const edit=await operation('87');
    assert.deepEqual([edit.status,edit.target.fieldOfView],['candidate',ctx.changed?63.25:42.5]);
    assert.equal((await operation('88')).status,'blocked');
    const display=JSON.parse(JSON.stringify(source.display));
    if(ctx.changed)display.camera.perspective.fov='3795000';
    assert.deepEqual(native.display,display);
    const keys=[native.resourceId,native.raster.resourceId];
    const sourceParts=unzipSync(ctx.original);
    await assert.rejects(()=>ctx.render({resource:native.resourceId}),/图像资源/u);
    const model=ctx.d.readPreviewResource(native.resourceId);
    assert.equal(model.mimeType,'model/gltf-binary');
    assert.deepEqual(Buffer.from(model.bytes),Buffer.from(sourceParts[native.resourceId]));
    assert.deepEqual(Buffer.from(await ctx.render({resource:native.raster.resourceId})),Buffer.from(sourceParts[native.raster.resourceId]));
    await ctx.reject(camera(180),/fieldOfView/u);
    await ctx.reject(camera(50,'88'),/embedded perspective/u);
    if(ctx.saved){
      const after=unzipSync(ctx.saved);
      const path='ppt/slides/slide1.xml';
      assert.deepEqual(Object.keys(after).filter(name=>!Buffer.from(after[name]).equals(sourceParts[name])),[path]);
      const before=Buffer.from(sourceParts[path]).toString();
      const now=Buffer.from(after[path]).toString();
      assert.ok(now.includes('fov="3795000"'));
      const lens=xml=>[...xml.matchAll(/<am3d:perspective fov="(\d+)"/gu)].map(m=>m[1]);
      assert.deepEqual(lens(now),['3795000',lens(before)[1]]);
    }
    return [native.display.camera.perspective.fov,external.display.camera.perspective.fov,...keys];
  });
}
