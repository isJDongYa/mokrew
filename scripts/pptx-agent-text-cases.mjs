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
import { unzipSync,zipSync } from 'fflate';

export function registerPptxAgentTextCases({scenario,cmd,batch,prepare,fromOriginal,text}) {
  const slideId = '256';
  const target = {slideId,shapeId:'3'};
  const current = (ctx,n) => fromOriginal(n,deck => deck)(ctx.original);

  scenario('PC-038','54',batch(
    cmd('replacePresentationFonts',{from:'Arial',to:'Verdana'}),
    cmd('replacePresentationFonts',{from:'PingFang SC',to:'Noto Sans CJK SC'})),async ctx => {
    const run = async shapeId => (await ctx.read({scope:'text',slideId,shapeId,detail:true})).paragraphs.items[0].runs.items[0];
    const literal = await run('4');
    const heading = await run('2');
    assert.equal(literal.fontRoles.latin,ctx.changed ? 'Verdana' : 'Arial');
    assert.equal(literal.fontRoles.eastAsian,ctx.changed ? 'Noto Sans CJK SC' : 'PingFang SC');
    assert.equal(literal.effective.fontRoles.latin,literal.fontRoles.latin);
    assert.equal(literal.effective.fontRoles.eastAsian,literal.fontRoles.eastAsian);
    assert.equal(heading.fontRoles.latin,'+mj-lt');
    const aliases = ctx.d.ast().authoredTypefaces.filter(name => name.startsWith('+')).sort();
    assert.deepEqual(aliases,['+mj-cs','+mj-ea','+mj-lt','+mn-cs','+mn-ea','+mn-lt']);
    if (ctx.saved) {
      const slide = Buffer.from(unzipSync(ctx.saved)['ppt/slides/slide1.xml']).toString();
      assert.ok(slide.includes('<a:ea typeface="Noto Sans CJK SC"'));
      assert.ok(slide.includes('<a:latin typeface="Verdana"'));
      assert.ok(slide.includes('<a:latin typeface="+mj-lt"'));
    }
    return [literal.text,literal.fontRoles,heading.fontRoles,aliases];
  },bytes => {
    const parts = unzipSync(bytes);
    const path = 'ppt/slides/slide1.xml';
    const source = Buffer.from(parts[path]).toString();
    parts[path] = Buffer.from(source.replace('<a:latin typeface="Arial"/>',
      '<a:latin typeface="Arial"/><a:ea typeface="PingFang SC"/>')
      .replace('Intake / control desk','Intake / 调度台'));
    return Buffer.from(zipSync(parts));
  });

  const sample = prepare('14',batch(...['256','258'].flatMap(id => [
    cmd('setShapeText',{slideId:id,shapeId:'2',paragraphs:text('BatchTag heading')}),
    cmd('setNotesText',{slideId:id,paragraphs:text('BatchTag note')}),
  ])));
  for (const include of [false,true]) {
    const command = cmd('replaceText',{search:'BatchTag',replacement:'UpdatedTag',
      ...(include ? {targets:['shape','notes']} : {})});
    scenario(include ? 'PC-070-with-notes' : 'PC-070-default','14',command,async ctx => {
      const search = async query => (await ctx.read({scope:'search',query})).matches.items.map(row => [row.slideId,row.target]);
      const after = await search('UpdatedTag');
      const retained = await search('BatchTag');
      const expected = [['256','shape'],['256','notes'],['258','shape'],['258','notes']];
      const changed = row => ctx.changed && (include || row[1] === 'shape');
      assert.deepEqual(after,expected.filter(changed));
      assert.deepEqual(retained,expected.filter(row => !changed(row)));
      assert.equal((await ctx.read({scope:'slide',slideId:'258'})).slide.hidden,true);
      assert.equal((await ctx.read({scope:'slide',slideId:'256'})).slide.hidden,false);
      await ctx.reject({...command,targets:['unsupported']},/replacement targets/u);
      return [after,retained];
    },sample);
  }

  scenario('PC-133','13',fromOriginal('13',deck => {
    const {hyperlink} = deck.slides[0].elements.find(s => s.id === '3').textBody.paragraphs[0].runs.find(run => run.hyperlink);
    return cmd('setShapeText',{...target,paragraphs:[
      {runs:[{text:'First line'}]},
      {runs:[{text:'Second '},{text:'citation',hyperlink}]},
    ]});
  }),async ctx => {
    const data = (await ctx.read({scope:'text',...target,detail:true})).paragraphs.items;
    const previous = current(ctx,'13').slides[0].elements;
    const other = previous.find(item => item.id === '2');
    const otherView = await ctx.read({scope:'shape',slideId,shapeId:'2'});
    assert.equal(otherView.shape.text,other.text);
    if (ctx.changed) {
      assert.deepEqual(data.map(p => p.text),['First line','Second citation']);
      assert.equal(data[0].runs.items[0].hyperlink,undefined);
      assert.equal(data[1].runs.items[1].hyperlink.target,'https://reports.example.invalid/citations');
    }
    return [data.map(p => p.runs.items.map(run => [run.text,run.hyperlink?.target])),other.text];
  });

  const nested = {slideId,shapeId:'4',paragraph:0,equation:0};
  const inside = '0.0.1.0.1.0.2';
  scenario('PC-178','49',cmd('setMathSlot',{...nested,address:inside,expected:'4',text:'19'}),async ctx => {
    const slot = address => ctx.read({scope:'math',...nested,address});
    const denominator = await slot(inside);
    const all = [];
    for (const [address,name,expected] of [['0.0.0','num','x^2'],['0.0.1.0.0','num','17'],
      [inside,'t',ctx.changed ? '19' : '4']]) {
      const {formula,node} = await slot(address);
      assert.equal(formula.id,denominator.formula.id);
      assert.equal(node.address,address);
      assert.equal(node.name,name);
      assert.equal(node.expected,expected);
      all.push([node.address,node.name,node.expected]);
    }
    for (const address of ['0.0','0.0.1.0']) {
      const branch = await slot(address);
      assert.equal(branch.node.name,'f');
      assert.deepEqual(branch.children.items.map(node => node.name),['num','den']);
    }
    await ctx.reject({...ctx.command,expected:'old value'},/source math slot changed/u);
    if (ctx.saved) {
      const report = await ctx.d.validateSchema({part:'ppt/slides/slide1.xml'});
      assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
    }
    return [denominator.formula.id,all];
  },bytes => {
    const parts = unzipSync(bytes), part = 'ppt/slides/slide1.xml';
    parts[part] = Buffer.from(Buffer.from(parts[part]).toString().replace(/<m:den>(.*?)<\/m:den>/su,
      '<m:den><m:f><m:num><m:r><m:t>17</m:t></m:r></m:num><m:den>$1</m:den></m:f></m:den>'));
    return Buffer.from(zipSync(parts));
  });

  const list = {slideId,shapeId:'6'};
  const paragraphs = async ctx => (await ctx.read({scope:'text',...list,detail:true})).paragraphs.items;
  const paragraphProperties = {marginLeft:36,indent:-14,bullet:{kind:'number',type:'arabicPeriod',startAt:9},
    spaceAfter:{kind:'points',value:11},lineSpacing:{kind:'percent',value:130}};
  const chars = replacements => cmd('setShapeTextCharacters',{...list,replacements});
  const replace = {paragraphIndex:1,runIndex:0,expected:'Check trailer seal',text:'Check trailer seal',paragraphProperties};
  const onlyParagraph = async (ctx,clean) => {
    const blocks = await paragraphs(ctx);
    const source = current(ctx,'22').slides[0].elements.find(shape => shape.id === '6').textBody.paragraphs;
    const native = ctx.d.ast().presentation.slides[0].elements.find(shape => shape.id === '6').textBody.paragraphs;
    assert.deepEqual(blocks.map(p => p.text),source.map(p => p.text));
    assert.deepEqual(blocks.map(p => p.level),[0,0,0]);
    assert.deepEqual(native[0],source[0]);
    assert.deepEqual(native[2],source[2]);
    assert.deepEqual(native[1].runs,source[1].runs);
    const block = blocks[1];
    assert.equal(block.indent,ctx.changed ? -14 : -22);
    assert.equal(block.marginLeft,ctx.changed ? 36 : 30);
    assert.equal(block.bullet.explicitStart,ctx.changed ? 9 : undefined);
    assert.equal(block.spaceAfter.value,ctx.changed ? 11 : 7);
    if (ctx.changed) assert.deepEqual(block.lineSpacing,paragraphProperties.lineSpacing);
    await ctx.reject(chars([{...replace,expected:'stale'}]),/changed/u);
    await ctx.reject(chars([{...replace,text:'Should not commit',paragraphProperties:{level:9}}]),/level/u);
    if (ctx.saved) {
      const xml = Buffer.from(unzipSync(ctx.saved)['ppt/slides/slide1.xml']).toString();
      assert.match(xml,/<a:buAutoNum[^>]*startAt="9"/u);
      assert.match(xml,/indent="-177800"/u);
      assert.match(xml,/<a:spcPct[^>]*val="130000"/u);
    }
    if (ctx.phase === 'before' || ctx.saved) {
      const {issues} = await ctx.d.validateSchema({part:'ppt/slides/slide1.xml'});
      const inherited = [
        '/p:sld/p:cSld/p:spTree/p:sp[4]/p:txBody/a:lstStyle/a:lvl1pPr[2]',
        '/p:sld/p:cSld/p:spTree/p:sp[4]/p:txBody/a:p[1]/a:r[2]/a:t',
        '/p:sld/p:cSld/p:spTree/p:sp[6]/p:txBody/a:lstStyle/a:lvl1pPr[2]',
      ];
      assert.deepEqual(issues.map(issue => issue.xpath),clean ? [] : inherited);
      assert.ok(issues.every(issue => issue.origin === 'inherited'));
    }
    return [block.text,block.indent,block.marginLeft,block.bullet,block.spaceAfter,block.lineSpacing];
  };
  scenario('PC-180','22',chars([replace]),ctx => onlyParagraph(ctx,false));
  scenario('PC-180-clean','22',chars([replace]),ctx => onlyParagraph(ctx,true),bytes => {
    const parts = unzipSync(bytes);
    const part = 'ppt/slides/slide1.xml';
    parts[part] = Buffer.from(Buffer.from(parts[part]).toString()
      .replace(/(<\/a:lvl9pPr>)<a:lvl1pPr>.*?<\/a:lvl1pPr>/gu,'$1')
      .replaceAll(' xml:space="preserve"',''));
    return Buffer.from(zipSync(parts));
  });

  const mixed = prepare('22',cmd('setShapeText',{...list,paragraphs:[
    {runs:[{text:'A',fontFamily:'Arial'},{text:'中',fontFamily:'PingFang SC'}]},
    {runs:[{text:'Bé',fontFamily:'Verdana'},{text:'文',fontFamily:'Songti SC',italic:true}]},
    {runs:[{text:'C',fontFamily:'Arial'}]},
  ]}));
  scenario('PC-179','22',cmd('setParagraphProperties',{...list,range:{start:3,end:7},properties:{marginLeft:18,level:1}}),
    async ctx => {
      const blocks = await paragraphs(ctx);
      assert.deepEqual(blocks.map(block => block.text),['A中','Bé文','C']);
      assert.deepEqual(blocks.map(block => block.level),ctx.changed ? [0,1,0] : [0,0,0]);
      const runs = blocks.flatMap(block => block.runs.items);
      assert.deepEqual(runs.map(run => run.fontFamily),['Arial','PingFang SC','Verdana','Songti SC','Arial']);
      assert.equal(runs[3].italic,true);
      assert.equal(runs[3].effective.italic,true);
      if (ctx.changed) assert.equal(blocks[1].marginLeft,18);
      return [blocks.map(block => block.level),runs.map(run => run.fontFamily)];
    },mixed);

  const format = (start,end) => cmd('formatTextRange',{...list,range:{start,end},style:{bold:true}});
  scenario('PC-174','22',format(4,7),async ctx => {
    const blocks = await paragraphs(ctx);
    const active = blocks[1].runs.items;
    assert.deepEqual(blocks.map(block => block.text),['A中','Bé文','C']);
    const selected = await ctx.read({scope:'text',...list,range:{start:4,end:7},detail:true});
    assert.equal(selected.text,'é文');
    assert.deepEqual(selected.runs.items.map(run => !!run.effective.bold),[ctx.changed,ctx.changed]);
    assert.equal(!!active[0].bold,false);
    assert.equal(active.at(-1).italic,true);
    await ctx.reject(format(5,7),/character/u);
    return active.map(run => [run.text,!!run.bold,run.fontFamily]);
  },mixed);

  const first = {start:1,end:4}, second = {start:5,end:8};
  const toPage = {kind:'internal',targetSlideId:'257',tooltip:'More details'};
  const rangeLink = (range,hyperlink) => cmd('setTextHyperlink',{slideId,shapeId:'2',range,hyperlink});
  const linkRuns = async ctx => (await ctx.read({scope:'text',slideId,shapeId:'2',detail:true})).paragraphs.items[0].runs.items;
  const links = async ctx => (await linkRuns(ctx)).filter(item => item.clickAction || item.hyperlink);
  const remove = cmd('deleteSlide',{slideId:'257'});
  const toSecond = sheet => sheet.find(page => page.id === '257').partPath;
  const both = batch(rangeLink(first,toPage),rangeLink(second,toPage));
  for (const clear of [true,false]) {
    scenario(clear ? 'PC-181-remove' : 'PC-181-add','11',clear ? rangeLink(first,null) : both,async ctx => {
      const selected = await links(ctx);
      const text = (await linkRuns(ctx)).map(run => run.text).join('');
      const changes = clear ? (ctx.changed ? [second] : [first,second]) : (ctx.changed ? [first,second] : []);
      assert.deepEqual(selected.map(run => run.text),changes.map(range => text.slice(range.start,range.end)));
      if (selected.length) {
        await ctx.reject(remove,/incoming slide action/u);
        const actions = selected.map(run => run.clickAction ?? run.hyperlink);
        assert.ok(actions.every(action => action.tooltip === toPage.tooltip));
        if (ctx.saved) {
          assert.equal(new Set(actions.map(action => action.relationshipId)).size,1);
          const resolved = toSecond(ctx.d.ast().presentation.slides);
          assert.ok(actions.every(action => action.target === resolved));
          const root = Buffer.from(unzipSync(ctx.saved)['ppt/slides/slide1.xml']).toString();
          const count = root.split('r:id="'+actions[0].relationshipId+'"').length-1;
          assert.equal(count,changes.length);
        }
      }
      return [text,selected.map(run => run.text)];
    },clear ? prepare('11',both) : undefined);
  }
  const action = cmd('setShapeAction',{slideId,shapeId:'3',action:{kind:'slide',targetSlideId:'257'}});
  scenario('PL-01','11',batch(rangeLink(first,null),{...action,action:null},remove,
    cmd('duplicateSlide',{slideId:'258',position:1,name:'Another page'})),async ctx => {
    const slides = ctx.d.ast().presentation.slides;
    const click = (await ctx.read({scope:'shape',slideId,shapeId:'3'})).shape.clickAction;
    const selected = await links(ctx);
    if (!ctx.changed) {
      assert.equal(click.target,toSecond(slides));
      assert.equal(selected.length,1);
      const deletion = (await ctx.read({scope:'slide',slideId:'257',detail:true})).deletion;
      assert.equal(deletion.allowed,false);
      const blocked = deletion.impacts.items.filter(row => row.result === 'blocked');
      assert.equal(blocked.length,2);
      assert.equal(blocked.find(row => row.shapeId === '2').paragraph,0);
      assert.equal(blocked.find(row => row.shapeId === '3').trigger,'click');
      await ctx.reject(remove,/incoming slide action/u);
      await ctx.reject(batch(rangeLink(first,null),remove),/incoming slide action/u);
      await ctx.reject(batch({...action,action:null},remove),/incoming slide action/u);
    } else {
      assert.equal(click,undefined);
      assert.equal(selected.length,0);
      assert.equal(slides[1].name,'Another page');
      assert.notEqual(slides[1].id,'257');
      await assert.rejects(() => ctx.read({scope:'slide',slideId:'257'}));
      await ctx.reject(rangeLink(first,toPage),/stale/u);
      await ctx.reject(action);
    }
    return [slides.map(page => page.id),selected.length,click?.target];
  },prepare('11',batch(rangeLink(first,toPage),action)));

  scenario('PC-151','54',cmd('setSlideMasterShapes',{slideId,showMasterShapes:false}),async ctx => {
    const summarize = deck => deck.slides.map(slide => [slide.id,slide.showMasterShapes,
      slide.inheritedElements.filter(e => e.inheritedFrom === 'master').map(item => item.id),
      slide.elements.map(item => [item.id,item.text,item.placeholder]),slide.background?.fill?.color]);
    const source = summarize(current(ctx,'54'));
    const live = summarize(ctx.d.ast().presentation);
    assert.ok(source[0][2].length);
    assert.deepEqual(live.slice(1),source.slice(1));
    assert.deepEqual(live[0],ctx.changed ? [slideId,false,[],...source[0].slice(3)] : source[0]);
    const slide = await ctx.read({scope:'slide',slideId});
    for (const row of slide.shapes.items) assert.ok(live[0][3].some(([id]) => id === row.shapeId));
    return live[0];
  });

  const title={slideId,shapeId:'2'};
  const token=(kind,start,text)=>cmd('insertTextToken',{...title,range:{start,end:start},token:{kind,text}});
  const setup=[
    cmd('setShapeTransform',{...title,bounds:{x:445566,y:493776,width:10744200,height:868680}}),
    cmd('formatTextRange',{...title,range:firstFour(),style:{bold:true,fontSize:17}}),
    cmd('setTextHyperlink',{...title,range:firstFour(),hyperlink:{kind:'internal',targetSlideId:'257',tooltip:'More details'}}),
    token('date',14,'2026-12-16'),
  ];
  function firstFour(){return {start:0,end:4};}
  const reset=cmd('resetSlidePlaceholders',{slideId});
  for (const clear of [false,true]) {
    scenario(clear?'PC-173-PL-06':'PL-06-position','17',clear?cmd('clearTextFormatting',title):reset,async ctx=>{
      const moved=!ctx.changed&&!clear;
      const restored=clear&&ctx.changed;
      const {shape}=await ctx.read({scope:'shape',...title,detail:true});
      assert.equal(shape.bounds.x,moved?445566:457200);
      assert.equal(shape.placeholderSources.transform,moved?'direct':'master');
      const {paragraphs}=await ctx.read({scope:'text',...title,detail:true});
      const runs=paragraphs.items[0].runs.items;
      assert.deepEqual(runs.map(run=>run.text),['Arri','val checks','2026-12-16']);
      assert.deepEqual(runs.map(run=>run.fontSize),restored?[undefined,undefined,undefined]:[17,34,34]);
      assert.deepEqual(runs.map(run=>run.effective.fontSize),restored?[44,44,44]:[17,34,34]);
      assert.equal(runs[0].bold,restored?undefined:true);
      assert.equal(runs[0].hyperlink.target,'ppt/slides/slide2.xml');
      assert.equal(runs[2].fieldType,'datetime1');
      if(ctx.saved){
        const xml=Buffer.from(unzipSync(ctx.saved)['ppt/slides/slide1.xml']).toString();
        assert.ok(xml.includes('<a:hlinkClick')&&xml.includes('type="datetime1"'));
      }
      return [shape.bounds,runs.map(run=>[run.effective.fontSize,run.hyperlink?.relationshipId,run.fieldId])];
    },prepare('17',batch(...setup,...(clear?[reset]:[]))));
  }

  const number=token('slideNumber',6);
  for (const reorder of [false,true]) {
    scenario(reorder?'PC-176-reorder':'PC-176-place','57',
      reorder?cmd('moveSlide',{slideId,position:2}):number,async ctx=>{
        const {paragraphs}=await ctx.read({scope:'text',...title,detail:true});
        const runs=paragraphs.items[0].runs.items;
        const field=runs.find(run=>run.fieldType==='slidenum');
        const value=reorder&&ctx.changed?'9':reorder||ctx.changed?'7':undefined;
        assert.equal(field?.text,value);
        assert.equal(runs.filter(run=>!run.fieldType).map(run=>run.text).join(''),'Layout color mapping');
        if(value) assert.match(field.fieldId,/^\{[0-9A-F-]{36}\}$/u);
        if(ctx.saved){
          const xml=Buffer.from(unzipSync(ctx.saved)['ppt/slides/slide1.xml']).toString();
          assert.ok(xml.includes('type="slidenum"')&&xml.includes('<a:t>'+value+'</a:t>'));
          assert.equal((await ctx.d.validateSchema({part:'ppt/slides/slide1.xml'})).issues.length,0);
        }
        return [runs.map(run=>run.text),field?.fieldId,field?.fieldType];
      },reorder?prepare('57',number):undefined);
  }
  const inlineEquation=cmd('insertMath',{...title,range:{start:7,end:7},text:'\\sqrt(y)/8'});
  const editDenominator=cmd('setMathSlot',{...title,paragraph:0,equation:0,address:'0.1',expected:'8',text:'19'});
  for (const edit of [false,true]) {
    scenario(edit?'PC-175-edit':'PC-175-insert','17',edit?editDenominator:inlineEquation,async ctx=>{
      const {paragraphs}=await ctx.read({scope:'text',...title,detail:true});
      const runs=paragraphs.items[0].runs.items;
      const den=edit&&ctx.changed?'19':edit||ctx.changed?'8':undefined;
      assert.deepEqual(runs.map(run=>run.text),den?['Arrival','(√(y))/'+den,' checks']:['Arrival checks']);
      assert.equal(runs[0].fontSize,34);
      assert.equal(runs.at(-1).fontSize,34);
      if(den){
        const {node}=await ctx.read({scope:'math',...title,paragraph:0,equation:0,address:'0.1'});
        assert.deepEqual([node.name,node.expected,node.editable],['den',den,true]);
        await ctx.reject(cmd('setMathSlot',{...title,paragraph:0,equation:0,address:'0.1',expected:'bad',text:'20'}),/changed|stale|expected|已更改/iu);
      }
      if(ctx.saved){
        const xml=Buffer.from(unzipSync(ctx.saved)['ppt/slides/slide1.xml']).toString();
        const choice=xml.split('<mc:Choice ')[1].split('</mc:Choice>')[0];
        const fallback=xml.split('<mc:Fallback>')[1].split('</mc:Fallback>')[0];
        for (const branch of [choice,fallback]) {
          assert.ok(branch.includes('<p:cNvPr id="2"'));
          assert.ok(branch.indexOf('Arrival')>=0&&branch.indexOf('Arrival')<branch.indexOf(' checks'));
        }
        assert.match(choice,/<m:oMath><m:f><m:num><m:rad>/u);
        assert.ok(choice.includes('<m:den><m:r><m:t>'+den+'</m:t>'));
        assert.ok(fallback.includes('<a:t>(√(y))/'+den+'</a:t>'));
        assert.ok(!fallback.includes('oMath'));
        assert.deepEqual((await ctx.d.validateSchema({part:'ppt/slides/slide1.xml'})).issues,[]);
      }
      return [runs.map(run=>run.text),den];
    },edit?prepare('17',inlineEquation):undefined);
  }
  // Same list, first three levels owned by lstStyle. A direct restart
  // changes the counter but must not flatten the inherited marker face.
  const list17={slideId,shapeId:'4'};
  const seed17=prepare('17',cmd('setShapeText',{...list17,paragraphs:['A','B','C','D','E'].map((value,i)=>({
    runs:[{text:value}],level:0,...(i?{}:{bullet:{kind:'number',type:'arabicPeriod',startAt:3}}),
  }))}));
  const listLevels=bytes=>{
    const files=unzipSync(seed17(bytes)),part='ppt/slides/slide1.xml';
    const xml=Buffer.from(files[part]).toString(),begin=xml.indexOf('<p:cNvPr id="4"');
    const style=(n,margin,size,family)=>'<a:lvl'+n+'pPr marL="'+margin*12700+'" indent="'+(-15*12700)+'">'
      +'<a:buFont typeface="'+family+'"/><a:buAutoNum type="arabicPeriod"/><a:defRPr sz="'+size*100+'"/></a:lvl'+n+'pPr>';
    const styleList='<a:lstStyle>'+style(1,24,20,'Arial')+style(2,48,18,'Georgia')+style(3,72,16,'Courier New')+'</a:lstStyle>';
    assert.ok(begin>0);
    files[part]=Buffer.from(xml.slice(0,begin)+xml.slice(begin).replace('<a:lstStyle/>',styleList));
    return Buffer.from(zipSync(files));
  };
  const changeLevel=(index,properties)=>cmd('setParagraphProperties',{...list17,range:{start:index*2,end:index*2+1},properties});
  const demoted=batch(changeLevel(1,{level:1}),changeLevel(2,{level:2}),changeLevel(3,{level:1}));
  const promoteNumber=changeLevel(2,{level:1});
  const base17=['3.','4.','5.','6.','7.'];
  const sub17=['3.','1.','1.','2.','4.'];
  const up17=['3.','1.','2.','3.','4.'];
  const restart17=['3.','1.','8.','9.','4.'];
  const numberedState=(name,command,prior,from,to)=>scenario('PL-10-'+name,'17',command,async ctx=>{
    const rows=(await ctx.read({scope:'text',...list17,detail:true})).paragraphs.items;
    const lines=(await ctx.read({scope:'layout',...list17})).boxes.items[0].lines;
    const markers=lines.map(line=>line.marker);
    const wanted=ctx.changed?to:from;
    assert.deepEqual(markers,wanted);
    const levels=wanted===base17?[0,0,0,0,0]:wanted===sub17?[0,1,2,1,0]:[0,1,1,1,0];
    for(const [index,row] of rows.entries()){
      const level=levels[index];
      assert.deepEqual([row.level,row.marginLeft,row.indent,row.defaultRunProperties.fontSize,row.bulletFont],
        [level,24*(level+1),-15,20-2*level,['Arial','Georgia','Courier New'][level]]);
      assert.equal(row.bulletFontInherited,true);
      assert.equal(row.bullet.explicitStart,index===0?3:index===2&&wanted===restart17?8:undefined);
    }
    if(ctx.saved){
      const xml=Buffer.from(unzipSync(ctx.saved)['ppt/slides/slide1.xml']).toString().split('<p:cNvPr id="4"')[1].split('</p:sp>')[0];
      assert.equal([...xml.matchAll(/<a:buFont /gu)].length,3);
      assert.equal((await ctx.d.validateSchema({part:'ppt/slides/slide1.xml'})).issueCount,0);
    }
    return [markers,rows.map(row=>row.bulletFont)];
  },bytes=>prior?prepare('17',prior)(listLevels(bytes)):listLevels(bytes));
  numberedState('demote',demoted,undefined,base17,sub17);
  numberedState('promote',promoteNumber,demoted,sub17,up17);
  numberedState('restart',changeLevel(2,{bullet:{kind:'number',type:'arabicPeriod',startAt:8}}),
    batch(...demoted.commands,promoteNumber),up17,restart17);

  const directional={slideId,shapeId:'5'};
  const rotateLabel=cmd('setShapeTransform',{...directional,transformProperty:'rotation',value:29});
  const checkBidi=async(ctx,expected,targets)=>{
    const selector={scope:'layout',...directional,detail:true,characterLimit:128};
    const box=(await ctx.read(selector)).boxes.items[0];
    const glyphs=box.characters.items;
    assert.deepEqual(box.limitations,[]);
    assert.ok(glyphs.every(g=>g.glyphIds?.length&&g.family));
    const text=expected??ctx.d.ast().presentation.slides[0].elements.find(s=>s.id==='5').text;
    const at=i=>glyphs.find(g=>g.start===i);
    for(const start of targets){
      const g=at(start);
      assert.equal(g.end,start+1);
      const [a,,c]=g.polygon;
      const region={x:Math.round((a.x+c.x)/2),y:Math.round((a.y+c.y)/2),width:80,height:80};
      const hit=(await ctx.read({scope:'region',page:1,snapshot:ctx.snapshot,region,detail:true})).hits.items.find(h=>h.shapeId==='5');
      assert.deepEqual(hit?.textRanges,[{start,end:start+1}]);
      const selected=await ctx.read({scope:'text',...directional,detail:true,range:{start,end:start+1}});
      assert.equal(selected.text,text.slice(start,start+1));
    }
    return {box,text,at,visual:glyphs.map(g=>[g.start,g.end,g.family,g.glyphIds,g.polygon])};
  };
  scenario('TE-10-direction','45',rotateLabel,async ctx=>{
    const {text,at,visual}=await checkBidi(ctx,null,[0,6,11,15,27,35,38,44,51]);
    for(const token of ['Gate B7','A12-34']){
      const i=text.indexOf(token);
      for(let j=i;j<i+token.length-1;j++)assert.ok(at(j).polygon[0].x<at(j+1).polygon[0].x);
    }
    assert.ok(at(2).polygon[0].x<at(1).polygon[0].x&&at(36).polygon[0].x<at(35).polygon[0].x);
    return visual;
  });
  const mixedLabel='中文 باب 123 检';
  scenario('PL-11','45',rotateLabel,async ctx=>{
    const {at,visual}=await checkBidi(ctx,mixedLabel,[0,1,3,4,5,7,8,9,11]);
    const chosen=await ctx.read({scope:'text',...directional,range:{start:1,end:10},detail:true});
    assert.equal(chosen.text,'文 باب 123');
    const order=[0,1,7,8,9,5,4,3,11];
    for(let i=1;i<order.length;i++)assert.ok(at(order[i-1]).polygon[0].x<at(order[i]).polygon[0].x);
    const delta=(at(1).polygon[0].y-at(0).polygon[0].y)/(at(1).polygon[0].x-at(0).polygon[0].x);
    assert.ok(Math.abs(delta-(ctx.changed?Math.tan(29*Math.PI/180):0))<.0001);
    return visual;
  },prepare('45',cmd('setShapeText',{...directional,paragraphs:[{runs:[{text:mixedLabel}]}]})));
  scenario('TE-10-font','missing154',rotateLabel,async ctx=>{
    const read=async shapeId=>(await ctx.read({scope:'layout',slideId,shapeId,detail:true})).boxes.items[0];
    const missing=await read('5');
    assert.deepEqual(missing.limitations,['missing-font-resource']);
    const warning=missing.fonts.find(f=>f.reason==='missing-font-resource');
    assert.equal(warning.requested,'Echo Ink Fixture Metric');
    const slot=missing.fontRanges.find(range=>range.font===missing.fonts.indexOf(warning));
    const actual=missing.characters.items.filter(g=>g.start>=slot.start&&g.start<slot.end);
    assert.ok(actual.length&&actual.every(g=>g.family===warning.family&&g.glyphIds.length));
    for(const id of ['4','6','7'])assert.ok((await read(id)).fonts.some(f=>f.family===warning.requested&&f.source==='embedded'));
    return [warning.family,warning.reason,actual.map(g=>[g.glyphIds,g.polygon])];
  });
}
