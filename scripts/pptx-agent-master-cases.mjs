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
import { unzipSync, zipSync } from 'fflate';

export function registerPptxAgentMasterCases({scenario,cmd,batch,prepare,fromOriginal}) {
  const master = n => 'ppt/slideMasters/slideMaster' + n + '.xml';
  const layout = n => 'ppt/slideLayouts/slideLayout' + n + '.xml';
  const onMaster = (kind,n,values) => cmd(kind,{masterPartPath:master(n),...values});
  const onLayout = (kind,n,values) => cmd(kind,{layoutPartPath:layout(n),...values});
  const byPart = (items,path) => items.find(item => item.partPath === path);
  const asLayout = (slideId,n) => onLayout('setSlideLayout',n,{slideId});
  const link = slide => [slide.id,slide.layout.partPath,slide.master.partPath,slide.theme.partPath];
  const inspect = async (ctx,{assign=false,remove=false}={}) => {
    const deck = ctx.d.ast().presentation;
    const source = fromOriginal('17',deck => deck)(ctx.original);
    const {masters,layouts,slides} = deck;
    const overview = await ctx.read({scope:'overview'});
    assert.equal(overview.masterCount,masters.length);
    assert.equal(overview.layoutCount,layouts.length);
    const paths = new Set();
    const identifiers = new Set();
    const unique = (set,id) => {
      assert.ok(id);
      assert.ok(!set.has(id),id);
      set.add(id);
    };
    for (const item of masters) {
      unique(paths,item.partPath);
      unique(identifiers,item.id);
      const details = (await ctx.read({scope:'master',masterPartPath:item.partPath,detail:true})).master;
      assert.deepEqual([details.id,details.name,details.partPath],[item.id,item.name,item.partPath]);
      assert.deepEqual(item.layoutPartPaths,item.layoutDeclarations.map(row => row.partPath));
      for (const declaration of item.layoutDeclarations) {
        unique(paths,declaration.partPath);
        unique(identifiers,declaration.id);
        const owned = byPart(layouts,declaration.partPath);
        assert.equal(owned.master.partPath,item.partPath);
        assert.equal(owned.master.name,item.name);
      }
    }
    assert.equal(paths.size,masters.length+layouts.length);
    const retained = remove && ctx.changed ? source.slides.slice(0,-1) : source.slides;
    assert.equal(slides.length,retained.length);
    for (const [index,slide] of slides.entries()) {
      if (!assign || !ctx.changed || index) assert.deepEqual(link(slide),link(retained[index]));
      const owner = byPart(masters,slide.master.partPath);
      assert.ok(owner.layoutPartPaths.includes(slide.layout.partPath));
      assert.equal(slide.master.name,owner.name);
    }
    return {deck,source};
  };
  const project = deck => deck.masters.map(item => [item.id,item.name,item.partPath,item.theme.partPath,
    item.layoutDeclarations.map(layout => [layout.id,layout.partPath])]);
  const bounds = {x:1651000,y:2159000,width:4699000,height:1905000};

  scenario('PC-029','17',batch(onLayout('addLayoutPlaceholder',13,{type:'chart',bounds}),
    onLayout('addLayoutPlaceholder',13,{type:'chart',bounds:{...bounds,x:6700000}})),async ctx => {
    const {deck} = await inspect(ctx);
    const selected = byPart(deck.layouts,layout(13)).elements;
    assert.equal(selected.length,ctx.changed ? 3 : 1);
    if (ctx.changed) {
      assert.deepEqual(selected.slice(1).map(shape => [shape.placeholder.type,shape.placeholder.index]),[['chart',2],['chart',3]]);
      assert.equal(new Set(selected.map(item => item.id)).size,3);
    }
    await ctx.reject(onLayout('addLayoutPlaceholder',13,{type:'invalid',bounds}),/placeholder type/u);
    return selected.map(item => [item.id,item.placeholder.type,item.placeholder.index]);
  });

  scenario('PC-030','17',batch(onMaster('addSlideLayout',2,{name:'Review layout'}),asLayout('256',14)),async ctx => {
    const {deck} = await inspect(ctx,{assign:true});
    assert.equal(deck.masters[1].layoutPartPaths.includes(layout(14)),ctx.changed);
    if (ctx.changed) {
      assert.equal(deck.slides[0].layout.partPath,layout(14));
      assert.equal(deck.slides[0].master.partPath,master(2));
      const view = await ctx.read({scope:'master',layoutPartPath:layout(14),detail:true});
      assert.equal(view.layout.name,'Review layout');
      assert.equal(view.layout.masterPartPath,master(2));
    }
    return [link(deck.slides[0]),deck.masters[1].layoutPartPaths];
  });

  for (const copy of [true,false]) {
    const command = onMaster(copy ? 'duplicateSlideMaster' : 'addSlideMaster',1,{name:'Review master'});
    scenario(copy ? 'PC-034' : 'PC-031','17',command,async ctx => {
      const {deck} = await inspect(ctx);
      assert.equal(deck.masters.length,ctx.changed ? 3 : 2);
      if (ctx.changed) {
        const [source,,added] = deck.masters;
        assert.equal(added.name,'Review master');
        assert.notEqual(added.theme.partPath,source.theme.partPath);
        const layouts = master => master.layoutPartPaths.map(path => byPart(deck.layouts,path).name);
        assert.deepEqual(layouts(added),copy ? layouts(source) : ['Blank']);
        if (copy) {
          assert.deepEqual(added.theme.colors,source.theme.colors);
          const shapes = master => master.elements.map(shape => [shape.id,shape.name,shape.bounds]);
          assert.deepEqual(shapes(added),shapes(source));
        }
        if (ctx.saved) assert.ok(Object.hasOwn(unzipSync(ctx.saved),added.theme.partPath));
      }
      return project(deck);
    });
  }

  scenario('PC-032','17',onLayout('deleteSlideLayout',13),async ctx => {
    const {deck} = await inspect(ctx);
    await ctx.reject(onLayout('deleteSlideLayout',6),/in use/u);
    assert.equal(deck.masters[1].layoutPartPaths.includes(layout(13)),!ctx.changed);
    if (ctx.saved) assert.ok(!Object.hasOwn(unzipSync(ctx.saved),layout(13)));
    return project(deck);
  });

  scenario('PC-033','17',onMaster('deleteSlideMaster',2),async ctx => {
    const {deck} = await inspect(ctx);
    await ctx.reject(onMaster('deleteSlideMaster',1),/in use/u);
    assert.equal(deck.masters.length,ctx.changed ? 1 : 2);
    assert.equal(deck.masters[0].theme.partPath,'ppt/theme/theme1.xml');
    if (!ctx.changed) assert.equal(deck.masters[1].theme.partPath,deck.masters[0].theme.partPath);
    if (ctx.saved) {
      const before = unzipSync(ctx.original), after = unzipSync(ctx.saved);
      for (const part of [master(2),layout(12),layout(13)]) assert.ok(!Object.hasOwn(after,part));
      assert.deepEqual(after['ppt/theme/theme1.xml'],before['ppt/theme/theme1.xml']);
    }
    return project(deck);
  },bytes => {
    const parts = unzipSync(bytes);
    const path = 'ppt/slideMasters/_rels/slideMaster2.xml.rels';
    parts[path] = Buffer.from(Buffer.from(parts[path]).toString().replace('../theme/theme3.xml','../theme/theme1.xml'));
    return Buffer.from(zipSync(parts));
  });

  scenario('PC-035','17',onLayout('moveSlideLayout',6,{position:0}),async ctx => {
    const {deck,source} = await inspect(ctx);
    const prior = source.masters[0].layoutPartPaths;
    const order = deck.masters[0].layoutPartPaths;
    assert.deepEqual(order,ctx.changed ? [layout(6),...prior.filter(p => p !== layout(6))] : prior);
    await ctx.reject(onLayout('moveSlideLayout',6,{position:500}),/outside/u);
    return order;
  });

  scenario('PC-036','17',onLayout('renameSlideLayout',13,{name:'Blank'}),async ctx => {
    const {deck} = await inspect(ctx);
    const readLayout = async n => (await ctx.read({scope:'master',layoutPartPath:layout(n),detail:true})).layout;
    const a = await readLayout(12);
    const b = await readLayout(13);
    assert.equal(a.name,'Blank');
    assert.equal(b.name,ctx.changed ? a.name : 'Calibration worksheet');
    assert.equal(a.partPath,layout(12));
    assert.equal(b.partPath,layout(13));
    assert.equal(byPart(deck.layouts,b.partPath).elements.length,1);
    return [a.name,b.name,a.partPath,b.partPath];
  });

  scenario('PC-037','17',onMaster('renameSlideMaster',1,{name:'Dispatch revision'}),async ctx => {
    const {deck,source} = await inspect(ctx);
    assert.equal(deck.masters[0].name,ctx.changed ? 'Dispatch revision' : 'Dispatch master');
    assert.equal(deck.masters[0].theme.partPath,source.masters[0].theme.partPath);
    assert.deepEqual(deck.masters[0].layoutDeclarations,source.masters[0].layoutDeclarations);
    return project(deck);
  });

  const handout = 'ppt/handoutMasters/handoutMaster1.xml';
  const paper = {width:9144000,height:6858000};
  const sheets = (count, handoutOrder) => cmd('setHandoutLayout',{masterPartPath:handout,count,handoutOrder});
  const originalPrint = {printWhat:'handouts3',colorMode:'clr',printHiddenSlides:false,frameSlides:false,scaleToFitPaper:true};
  const inspectPaper = async (ctx,values,turn=false) => {
    const {read,d,changed,reject} = ctx;
    const source = fromOriginal('42',deck=>deck)(ctx.original);
    const {masters,paperSize} = await read({scope:'auxiliary-master'});
    const {printProperties,slideSize} = await read({scope:'overview'});
    const expected = changed ? {...originalPrint,...values} : source.printProperties;
    assert.deepEqual(printProperties,expected);
    assert.deepEqual(slideSize,source.slideSize);
    assert.deepEqual(paperSize,turn && changed ? paper : source.notesSize);
    const master = masters.items.find(m => m.kind==='handout');
    assert.equal(master.masterPartPath,handout);
    assert.equal(master.printLayout.count,Number(expected.printWhat.match(/\d+/u)?.[0] ?? 6));
    assert.equal(master.printLayout.order,expected.handoutOrder);
    const deck = d.ast().presentation;
    const ordinary = model => model.slides.map(s => [s.id,s.elements.map(e=>[e.id,e.bounds,e.text]),s.notes?.text]);
    assert.deepEqual(ordinary(deck),ordinary(source));
    const fields = [];
    for (const key of ['notesMasters','handoutMasters']) {
      const [m] = deck[key];
      for (const e of m.elements.filter(e => e.placeholder)) {
        const {shape} = await read({scope:'auxiliary-master',masterPartPath:m.partPath,shapeId:e.id});
        assert.equal(shape.placeholder.type,e.placeholder.type);
        assert.deepEqual(shape.bounds,e.bounds);
        const before = source[key][0].elements.find(x=>x.id===e.id);
        assert.equal(e.text,before.text);
        if (e.placeholder.type==='hdr') assert.equal(shape.text,key==='notesMasters'?'Inspection reference':'Harbor inspection');
        if (!turn || !changed) assert.deepEqual(e.bounds,before.bounds);
        fields.push([e.placeholder.type,shape.bounds]);
      }
    }
    assert.ok(fields.some(([name])=>name==='body'));
    assert.ok(fields.some(([name])=>name==='sldImg'));
    await reject(sheets(4,'reverse'),/handout order/u);
    await reject(sheets(5,'row'),/accepts 1/u);
    if (ctx.saved) {
      const orig = unzipSync(ctx.original), after = unzipSync(ctx.saved);
      for (const name of Object.keys(orig).filter(key=>key.startsWith('ppt/slides/'))) assert.deepEqual(after[name],orig[name],name);
      if (expected.handoutOrder) {
        const xml = Buffer.from(after['ppt/presProps.xml']).toString();
        assert.equal(xml.split('<mkHandout:order ').length,2);
        assert.ok(xml.includes('val="'+expected.handoutOrder+'"'));
      }
    }
    return [paperSize,printProperties,fields];
  };
  const turn = cmd('setHandoutPaper',{masterPartPath:handout,...paper});
  scenario('PC-040 PC-041 PL-08','42',batch(sheets(6,'column'),turn),ctx =>
    inspectPaper(ctx,{printWhat:'handouts6',handoutOrder:'column'},true));
  scenario('PC-040','42',sheets(6,'row'),ctx =>
    inspectPaper(ctx,{printWhat:'handouts6',handoutOrder:'row'}),prepare('42',sheets(6,'column')));
  for (const printWhat of ['notes','handouts4']) {
    const flags = {printHiddenSlides:true,colorMode:'gray',frameSlides:true,handoutOrder:'column'};
    scenario('PC-072-'+printWhat,'42',batch(cmd('setPrintProperties',flags),cmd('setPrintProperties',{printWhat})),
      ctx=>inspectPaper(ctx,{...flags,printWhat}));
  }

  const title = {slideId:'256',shapeId:'2'};
  const reset = cmd('resetSlidePlaceholders',{slideId:'256'});
  scenario('PC-042','17',onLayout('setLayoutPlaceholder',6,{shapeId:'2',bounds}),async ctx => {
    const {deck,source} = await inspect(ctx);
    const project = [];
    for (const [i,slide] of deck.slides.entries()) {
      const current = (await ctx.read({scope:'shape',slideId:slide.id,shapeId:'2',detail:true})).shape;
      const prior = source.slides[i].elements.find(e=>e.id==='2');
      assert.equal(current.text,prior.text);
      assert.deepEqual(current.bounds,ctx.changed && !i ? bounds : prior.bounds);
      if (ctx.changed) assert.equal(current.placeholderSources.transform,i?'direct':'layout');
      project.push([slide.id,current.bounds]);
    }
    return project;
  },prepare('17',reset));

  scenario('PC-146','17',reset,async ctx => {
    const {deck,source} = await inspect(ctx);
    const a = deck.slides[0], b = source.slides[0];
    const updated = (await ctx.read({scope:'shape',...title,detail:true})).shape;
    assert.equal(updated.text,b.elements[0].text);
    assert.equal(a.directElements[0].transformExplicit,!ctx.changed);
    assert.equal(updated.placeholderSources.transform,ctx.changed?'master':'direct');
    if(ctx.changed) assert.deepEqual(updated.bounds,byPart(deck.layouts,a.layout.partPath).effectiveElements.find(e=>e.id==='2').bounds);
    const simple = e=>[e.id,e.bounds,e.text,e.fill];
    assert.deepEqual(a.elements.slice(1).map(simple),b.elements.slice(1).map(simple));
    return [updated.bounds,updated.placeholderSources.transform];
  });

  scenario('PC-043','54',cmd('setPresentationTheme',{themePartPath:'ppt/theme/theme3.xml'}),async ctx => {
    const {read,d,changed,saved,original} = ctx;
    const theme = 'ppt/theme/theme'+(changed?'3':'1')+'.xml';
    for(const item of fromOriginal('54',deck=>deck.masters)(original)) {
      const projection=(await read({scope:'master',masterPartPath:item.partPath,detail:true})).master;
      assert.equal(projection.theme.partPath,changed?theme:item.theme.partPath);
    }
    assert.equal((await read({scope:'slide',page:1})).slide.theme.partPath,theme);
    const fill=(await read({scope:'shape',page:1,shapeId:'3'})).shape.fill;
    assert.equal(fill.scheme,'accent1');
    assert.equal(fill.color,changed?'#447D84':'#B23E35');
    const direct = (await read({scope:'text',...title,detail:true})).paragraphs.items[0].runs.items[0];
    assert.equal(direct.color,'#15364E');
    if (saved) {
      const parts = unzipSync(saved), old=unzipSync(original);
      assert.deepEqual(parts['ppt/slides/slide1.xml'],old['ppt/slides/slide1.xml']);
      assert.match(Buffer.from(parts['ppt/slideMasters/_rels/slideMaster1.xml.rels']).toString(),/theme3\.xml/u);
    }
    return [theme,fill.color,direct.color];
  });

  const fonts = {majorLatin:'Georgia',minorLatin:'Arial',majorEastAsian:'Songti SC',minorEastAsian:'PingFang SC',
    majorComplexScript:'Al Bayan',minorComplexScript:'Tahoma'};
  scenario('PC-044','17',onMaster('setSlideMasterFonts',1,{fonts}),async ctx => {
    const deck = ctx.d.ast().presentation;
    const source = fromOriginal('17',deck=>deck)(ctx.original);
    const projected = (await ctx.read({scope:'master',masterPartPath:master(1),detail:true})).master;
    assert.deepEqual(projected.theme.fonts,deck.masters[0].theme.fonts);
    assert.equal(projected.theme.partPath!==source.masters[0].theme.partPath,ctx.changed);
    const family = deck.masters[0].theme.fonts;
    assert.deepEqual(family,ctx.changed?fonts:source.masters[0].theme.fonts);
    assert.deepEqual(deck.masters[1].theme.fonts,source.masters[1].theme.fonts);
    const selected = [];
    for(const [shapeId,role] of [['2','major'],['4','minor']]) {
      const target = {slideId:title.slideId,shapeId};
      const first = (await ctx.read({scope:'text',...target,detail:true})).paragraphs.items[0].runs.items[0];
      assert.equal(first.sources.resolvedFontFamily,'theme.'+role+'Latin');
      const box = (await ctx.read({scope:'layout',...target,width:960})).boxes.items[0];
      const resolved = [0,3,4].map(offset=>{
        const range=box.fontRanges.find(r=>r.start<=offset&&offset<r.end);
        return box.fonts[range.font].requested;
      });
      if(ctx.changed)assert.deepEqual(resolved,['Latin','EastAsian','ComplexScript'].map(key=>fonts[role+key]));
      selected.push(resolved);
    }
    return [family,selected];
  },bytes=>{
    const parts=unzipSync(bytes),part='ppt/slides/slide1.xml';
    const xml=Buffer.from(parts[part]).toString().replace('Arrival checks','ABC中مرحبا')
      .replace('<a:latin typeface="Aptos"/></a:rPr><a:t>Intake / control desk',
        '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:rPr><a:t>ABC中مرحبا');
    parts[part]=Buffer.from(xml);
    return Buffer.from(zipSync(parts));
  });

  scenario('PC-046','17',batch(onMaster('setSlideMasterPreserve',2,{preserve:true}),cmd('deleteSlide',{slideId:'261'})),
    async ctx => {
      const {deck} = await inspect(ctx,{remove:true});
      const selected = byPart(deck.masters,master(2));
      assert.equal(selected.preserve,ctx.changed);
      assert.deepEqual(deck.slides.filter(slide => slide.master.partPath === selected.partPath).map(s => s.id),
        ctx.changed ? [] : ['261']);
      const value = (await ctx.read({scope:'master',masterPartPath:master(2),detail:true})).master;
      assert.equal(value.preserve,ctx.changed);
      return [selected.partPath,selected.preserve,deck.slides.map(link)];
    },prepare('17',asLayout('261',13)));

  const insert = onLayout('addSlide',4,{position:1,name:'Comparison'});
  scenario('PC-138','17',insert,async ctx=>{
    const {slides,layouts} = ctx.d.ast().presentation;
    const ids = (await ctx.read({scope:'slides'})).slides.items.map(s=>s.slideId);
    assert.deepEqual(ids,ctx.changed ? ['256','262','257','258','259','260','261'] : ['256','257','258','259','260','261']);
    if(ctx.changed) {
      const inserted=slides[1], template=byPart(layouts,layout(4));
      assert.equal(inserted.layout.partPath,template.partPath);
      assert.equal(inserted.name,'Comparison');
      assert.deepEqual(inserted.elements.map(e=>[e.placeholder.type,e.placeholder.index]),[['title',undefined],['obj',1],['obj',2]]);
      assert.ok(inserted.directElements.every(e=>!e.transformExplicit&&!e.text));
      for (const obj of inserted.elements) {
        const record = (await ctx.read({scope:'shape',slideId:'262',shapeId:obj.id})).shape;
        const slot=template.effectiveElements.find(e=>e.placeholder?.index===obj.placeholder.index);
        assert.deepEqual(record.bounds,slot.bounds);
      }
      if(ctx.saved){
        const parts=unzipSync(ctx.saved);
        assert.ok(inserted.relationshipId);
        assert.ok(Buffer.from(parts['ppt/presentation.xml']).toString().includes('id="262"'));
        const path=inserted.partPath.replace('slides/','slides/_rels/')+'.rels';
        assert.ok(Buffer.from(parts[path]).toString().includes('../slideLayouts/slideLayout4.xml'));
      }
    }
    return ids;
  });

  const pair = ['First prompt','Second response'];
  const dualBody = bytes=>{
    const parts=unzipSync(bytes);
    parts[layout(4)]=Buffer.from(Buffer.from(parts[layout(4)]).toString()
      .replace('<p:ph sz="half" idx="1"/>','<p:ph type="body" sz="half" idx="3"/>')
      .replace('<p:ph sz="half" idx="2"/>','<p:ph type="body" sz="half" idx="1"/>'));
    const body=pair.map((text,i)=>cmd('setShapeText',{slideId:'262',shapeId:String(i+3),paragraphs:[{runs:[{text}]}]}));
    return prepare('17',batch(insert,...body,cmd('setShapeTransform',{slideId:'262',shapeId:'3',bounds})))(Buffer.from(zipSync(parts)));
  };
  scenario('PC-152 PL-05','17',asLayout('262',5),async ctx=>{
    const {slides,layouts}=ctx.d.ast().presentation;
    const slide=slides[1];
    const template=byPart(layouts,layout(ctx.changed?5:4));
    assert.equal(slide.layout.partPath,template.partPath);
    const body=slide.elements.filter(e=>e.placeholder?.type==='body');
    assert.equal(body.length,2);
    const results=[];
    for(const [i,text] of pair.entries()){
      const obj=(await ctx.read({scope:'shape',slideId:slide.id,shapeId:String(i+3),detail:true})).shape;
      const index=i===0?3:1;
      assert.equal(obj.text,text);
      assert.equal(obj.placeholder.index,index);
      const slot=template.effectiveElements.find(e=>e.placeholder?.index===index);
      assert.equal(obj.placeholderSources.layout.shapeId,slot.id);
      assert.deepEqual(obj.bounds,i===0 ? bounds : slot.bounds);
      assert.equal(obj.placeholderSources.transform,i===0?'direct':'layout');
      results.push([text,index,obj.bounds,obj.placeholderSources.layout.shapeId]);
    }
    return [template.partPath,results];
  },dualBody);

  const applyAll = cmd('applySlideTransition',{sourceSlideId:'305',targetSlideIds:['257','259']});
  scenario('PC-139','48',batch(applyAll,
    cmd('setSlideTransition',{slideId:'257',patch:true,transition:{advanceAfterMs:4400,advanceOnClick:false}}),
    cmd('setSlideTransitionSound',{slideId:'259',action:{kind:'stop'}})),async ctx=>{
    const times = await Promise.all([2,4,5,6].map(async page=>(await ctx.read({scope:'timing',page})).transition));
    const [a,b,source,other] = times;
    assert.equal(source.sound.loop,true);
    assert.equal(source.sound.resourceId,'ppt/media/harbor-cue.wav');
    assert.equal(source.advanceAfterMs,undefined);
    assert.equal(other.stopSound,true);
    if(ctx.changed){
      assert.deepEqual([a.type,b.type],['blinds','blinds']);
      assert.equal(a.sound.resourceId,source.sound.resourceId);
      assert.deepEqual([a.advanceAfterMs,a.advanceOnClick,b.advanceAfterMs,b.advanceOnClick],[4400,false,undefined,true]);
      assert.equal(b.stopSound,true);
      assert.equal(b.sound,undefined);
      if(ctx.saved){
        const old=unzipSync(ctx.original),after=unzipSync(ctx.saved);
        for(const name of ['ppt/slides/slide5.xml','ppt/slides/slide6.xml',source.sound.resourceId])assert.deepEqual(after[name],old[name]);
      }
    }else assert.deepEqual([a.type,a.advanceAfterMs,b.type,b.advanceAfterMs],['push',3500,'cut',3500]);
    return times.map(t=>[t.type,t.advanceOnClick,t.advanceAfterMs,t.stopSound,t.sound?.resourceId]);
  });

  const wall='ppt/media/background-quadrants.png';
  const bg=background=>cmd('setSlideBackground',{slideId:'259',background});
  const fills=[{kind:'solid',color:'#204050'},{kind:'solid',scheme:'accent1'},null];
  for(const [i,value] of fills.entries()){
    scenario('PC-147-'+['direct','theme','reset'][i],'56',bg(value),async ctx=>{
      const slide=(await ctx.read({scope:'slide',page:4})).slide;
      const mode=(i+Number(ctx.changed))%3;
      const fill=slide.background.fill;
      assert.equal(slide.backgroundOrigin,mode?'slide':'layout');
      if(!mode) assert.equal(fill.resourceId,wall);
      else {
        assert.equal(fill.color,mode===1?'#204050':'#E29E2C');
        assert.equal(fill.scheme,mode===1?undefined:'accent1');
      }
      const sibling=(await ctx.read({scope:'slide',page:6})).slide;
      assert.equal(sibling.backgroundOrigin,'layout');
      assert.equal(sibling.background.fill.resourceId,wall);
      return [slide.backgroundOrigin,fill.color,fill.scheme,fill.resourceId];
    },i ? prepare('56',bg(fills[i-1])) : undefined);
  }
  const alt='ppt/media/alternate-background.png';
  scenario('PC-148','56',bytes=>cmd('setSlideBackgroundImage',{slideId:'256',background:{
    mimeType:'image/png',dataBase64:Buffer.from(unzipSync(bytes)[alt]).toString('base64'),mode:'stretch',
  }}),async ctx=>{
    const source=unzipSync(ctx.original);
    const pages=await Promise.all([1,4,6].map(async page=>(await ctx.read({scope:'slide',page})).slide));
    const [a,b,c]=pages.map(s=>s.background.fill.resourceId);
    assert.deepEqual(pages.map(p=>p.backgroundOrigin),['slide','layout','layout']);
    assert.equal(a===wall,!ctx.changed);
    assert.equal(b,wall);
    assert.equal(c,wall);
    const expected=source[ctx.changed?alt:wall];
    assert.deepEqual(Buffer.from(await ctx.render({resource:a})),Buffer.from(expected));
    if(ctx.saved){
      const parts=unzipSync(ctx.saved);
      assert.deepEqual(parts[wall],source[wall]);
      assert.deepEqual(parts[a],expected);
    }
    return [a,b,c];
  });

  const fields = (slideId,props)=>cmd('setSlideFooter',{slideId,...props});
  const date = '2026-12-16';
  scenario('PC-149','57',batch(fields('257',{date,dateAutomatic:true}),fields('257',{showNumber:true}),
    fields('257',{footer:'Field sample'}),fields('258',{date,showNumber:true,footer:'Control'}),
    fields('256',{date:null,showNumber:false,footer:null})),async ctx=>{
    const projected=[];
    for(const [index,s] of ctx.d.ast().presentation.slides.entries()){
      const selected=s.elements.filter(e=>['sldNum','ftr','dt'].includes(e.placeholder?.type));
      const visible=ctx.changed ? index===1||index===2 : index===0;
      assert.equal(selected.length,visible?3:0);
      for(const e of selected){
        const first=(await ctx.read({scope:'text',slideId:s.id,shapeId:e.id,detail:true})).paragraphs.items[0];
        const role=e.placeholder.type;
        assert.equal(first.text,role==='dt'?(index?date:'Original'):role==='sldNum'?String(7+index):!index?'Title footer':index===1?'Field sample':'Control');
        const expected=role==='dt'&&index===1?'datetime1':role==='sldNum'?'slidenum':undefined;
        assert.equal(first.runs.items[0].fieldType,expected);
        projected.push([s.id,e.id,role,first.text,expected,first.runs.items[0].fieldId]);
      }
    }
    await ctx.reject(fields('257',{date:'',footer:'Retain'}),/footer date/u);
    await ctx.reject(fields('257',{dateAutomatic:true}),/cached date/u);
    return projected;
  },prepare('57',fields('256',{date:'Original',footer:'Title footer',showNumber:true})));

  const paneLayout = {left:25.31,top:68.42,horizontalSplitter:'minimized',verticalSplitter:'restored'};
  const guides = [{orientation:'vertical',position:2133600},{orientation:'horizontal',position:1220787.5}];
  const setView = props=>cmd('setViewProperties',props);
  scenario('PC-075','10',setView({zoomPercent:174,paneLayout,guides}),async ctx=>{
    const source=fromOriginal('10',s=>s.viewProperties)(ctx.original);
    const {viewProperties:v}=await ctx.read({scope:'overview',detail:true});
    const data=ctx.d.ast().presentation.viewProperties;
    const factor={numerator:174,denominator:100};
    const expected=ctx.changed ? {...source,slideViewport:{...source.slideViewport,variableScale:false,scale:{x:factor,y:factor}},
      normalView:{...source.normalView,horizontalSplitter:'minimized',verticalSplitter:'restored',
        left:{percentage:paneLayout.left,autoAdjust:false},top:{percentage:paneLayout.top,autoAdjust:true}},guides} : source;
    assert.deepEqual(data,expected);
    assert.deepEqual(v.normalView,expected.normalView);
    assert.deepEqual(v.slideViewport,expected.slideViewport);
    assert.deepEqual(v.guides.items,expected.guides);
    for (const zoomPercent of [9,401,40.9])await ctx.reject(setView({zoomPercent}),/zoom/u);
    await ctx.reject(setView({paneLayout:{top:100.1}}),/pane size/u);
    await ctx.reject(setView({paneLayout:{horizontalSplitter:'bad'}}),/splitter state/u);
    if(ctx.saved) {
      const before=unzipSync(ctx.original),after=unzipSync(ctx.saved);
      const changed=Object.keys(after).filter(k=>!Buffer.from(after[k]).equals(before[k]));
      assert.deepEqual(changed,['ppt/viewProps.xml']);
      const report=await ctx.d.validateSchema({});
      assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
    }
    return v;
  });
}
