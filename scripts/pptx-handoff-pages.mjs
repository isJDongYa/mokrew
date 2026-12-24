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
// Shared read-only observations for independent UI and command controls.
// Dispatch and document management stay with each isolated driver.
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {sha256} from './pptx-external-agent-roundtrip.mjs';

export const pageCases={
  P049:'pptx-04-classic-aspect-ratio.pptx',P056:'pptx-10-saved-view-and-guides.pptx',
  P057:'pptx-11-zoom-navigation.pptx',P060:'pptx-14-sections-outline-and-notes.pptx',
  P088:'pptx-41-sync-and-programmable-tags.pptx',P103:'pptx-57-handout-paper-slide-fields-and-notes.pptx',
  P120:'pptx-75-master-font-transform-comparison.pptx',
};
export const designCases={
  P087:'pptx-40-master-colors-and-backgrounds.pptx',P089:'pptx-42-notes-and-handout-masters.pptx',
  P100:'pptx-54-theme-gallery-and-font-replacement.pptx',P102:'pptx-56-native-background-picture-and-pattern.pptx',
  P107:'pptx-61-native-blank-presentation.pptx',
};
export const importCases={P062:'pptx-01-operations-briefing.pptx',P062Link:'pptx-01-operations-briefing.pptx'};
export const donorName='pptx-16-cross-file-slide-import.pptx';
const outside='https://example.invalid/p062/reference';
const page=(d,id)=>d.slides.find(s=>s.id===id);
const shape=(d,id,key)=>page(d,id).elements.find(o=>o.id===key);
const number=s=>s.elements.some(o=>o.placeholder?.type==='sldNum');
const target=(d,a)=>a?.targetSlideId??d.slides.find(s=>s.partPath===a?.target)?.id;
const guide=(d,index,pt)=>d.viewProperties.guides.map((g,i)=>i===index?{...g,position:pt*12700}:g);
const notes=(d,id,c)=>page(d,id).notes.text+'\nM-'+c+'-B Shift change\nM-'+c+'-B Handoff checked';
const titles={
  P057:'M-P057-B Control room',P060:'M-P060-A Calibration window',P088:'M-P088-B Local placeholder',
};
const order=d=>d.slides.map(s=>s.id);
const children=d=>shape(d,'259','7').children;
export function observePage(code,d){
  switch(code){
    case 'P062':case 'P062Link':{
      const imported=d.slides.filter(s=>['Source control desk','Handoff record','Source-only appendix'].includes(s.name));
      return {order:order(d),imported:imported.map(s=>{
        const link=s.elements.find(o=>o.id==='4');
        return {id:s.id,part:s.partPath,layout:s.layout.partPath,title:s.elements.find(o=>o.id==='6').text,
          click:target(d,link.clickAction),hover:target(d,link.hoverAction),external:s.elements.find(o=>o.id==='3').clickAction?.target};
      })};
    }
    case 'P089':{
      const boxes=m=>m.elements.filter(s=>s.placeholder?.type).map(s=>[s.id,s.placeholder.type,s.bounds]);
      return {notes:boxes(d.notesMasters[0]),handout:boxes(d.handoutMasters[0]),paper:d.notesSize};
    }
    case 'P100':return {fonts:d.masters.map(m=>m.theme.fonts),body:shape(d,'256','4').textBody.paragraphs
      .map(p=>p.runs.map(r=>[r.text,r.fontFamily,r.fontRoles]))};
    case 'P087':return {accent:d.masters.map(m=>m.theme.colors.accent1),fonts:d.masters.map(m=>m.theme.fonts.majorLatin),layouts:d.slides.map(s=>s.layout.partPath),
      masters:d.slides.map(s=>s.master.partPath),local:page(d,'261').background?.fill};
    case 'P102':return {fills:d.slides.map(s=>s.background?.fill),scope:d.slides.map(s=>s.backgroundOrigin)};
    case 'P107':return {ids:order(d),owners:d.slides.map(s=>[s.master.partPath,s.layout.partPath]),
      boxes:d.slides.map(s=>s.elements.map(e=>[e.id,e.bounds,e.text]))};
    case 'P049':return {paper:d.slideSize,bounds:shape(d,'256','3').bounds,table:shape(d,'257','5').rows.map(r=>r.cells.map(c=>c.text))};
    case 'P056':return {view:d.viewProperties,bounds:shape(d,'256','5').bounds};
    case 'P057':{
      const button=shape(d,'256','4');
      return {order:order(d),target:target(d,button.clickAction),caption:button.text,title:shape(d,'257','2').text};
    }
    case 'P060':return {heading:shape(d,'256','2').text,notes:page(d,'256').notes.text,sections:d.sections};
    case 'P088':return {order:order(d),titles:['256','257'].map(id=>shape(d,id,'2').text),
      bindings:d.slides.map(s=>[s.id,s.customerData,s.tags]),sections:d.sections};
    case 'P103':return {numbers:d.slides.map(number),notes:page(d,'256').notes.text,paper:d.notesSize};
    case 'P120':return {fonts:d.masters.map(m=>m.theme.fonts),members:children(d).map(s=>[s.id,s.bounds]),group:shape(d,'259','7').bounds};
    default:assert.fail('unregistered page control '+code);
  }
}
export function registerPageControls({scenario,command,at,address,text,base,open,output}){
  if(['import','all'].includes(process.env.MOKREW_HANDOFF_UI_SET)){
    for(const [code,fixture] of Object.entries(importCases))scenario(code,fixture,deck=>{
      const source=join(base,donorName),original=readFileSync(source);
      const donor=open(source,original);
      let bytes;
      try{
        if(code==='P062Link'){
          const op=at(address(256,3),'setShapeAction',{action:{kind:'external',target:outside}});
          assert.equal(donor.apply(op).changed,true);assert.equal(donor.undo(),true);assert.equal(donor.redo(),true);
          bytes=donor.serialize({archiveMode:'incremental'});
        }else bytes=original;
      }finally{donor.close()}
      writeFileSync(join(output,code,'donor.pptx'),bytes);
      const record={donor:donorName,original:sha256(original),copied:sha256(bytes),derived:code==='P062Link'};
      writeFileSync(join(output,code,'donor.json'),JSON.stringify(record,null,2)+'\n');
      return {
        actions:[()=>command('importSlides',{position:1,theme:'source',slideNumbers:[1,2,3],dataBase64:Buffer.from(bytes).toString('base64')}),
          d=>command('moveSlide',{slideId:d.slides[2].id,position:1}),
          d=>text(d,d.slides[2].id,6,'M-P062-C Control desk')],
        observe(d,n){
          const live=observePage(code,d);
          assert.equal(live.imported.length,n?3:0);
          assert.equal(new Set(live.order).size,live.order.length);
          assert.deepEqual(live.order.filter(id=>!live.imported.some(s=>s.id===id)),order(deck));
          if(n){
            const [control,handoff,appendix]=n===1?live.imported:[live.imported[1],live.imported[0],live.imported[2]];
            assert.equal(control.click,handoff.id);assert.equal(control.hover,appendix.id);
            assert.equal(handoff.click,control.id);assert.equal(appendix.click,handoff.id);
            assert.equal(control.title,n===3?'M-P062-C Control desk':'Source control desk');
            assert.equal(control.external,record.derived?outside:undefined);
          }
          assert.equal(sha256(readFileSync(source)),record.original);
          return live;
        },
      };
    });
    if(process.env.MOKREW_HANDOFF_UI_SET==='import')return;
  }
  const setNotes=(deck,id,c)=>command('setNotesText',{slideId:id,paragraphs:notes(deck,id,c).split('\n').map(text=>({runs:[{text}]}))});
  const change=(id,name)=>command('moveSlide',{slideId:id,position:name});
  const move=(d,slideId,shapeId,bounds)=>command('setShapeTransform',{slideId,shapeId,bounds:{...shape(d,slideId,shapeId).bounds,...bounds}});
  const cases=process.env.MOKREW_HANDOFF_UI_SET==='design'?designCases:process.env.MOKREW_HANDOFF_UI_SET==='pages'?pageCases:{...pageCases,...designCases};
  for(const [code,file] of Object.entries(cases))scenario(code,file,(deck,original)=>{
    const before=observePage(code,deck);
    const plan=()=>{
      switch(code){
        case 'P089':{
          const box=(master,type,values)=>{
            const s=master.elements.find(o=>o.placeholder?.type===type);
            return command('setAuxiliaryMasterPlaceholder',{masterPartPath:master.partPath,shapeId:s.id,bounds:{...s.bounds,...values}});
          };
          return [d=>box(d.notesMasters[0],'ftr',{width:245*12700}),d=>box(d.handoutMasters[0],'dt',{x:300*12700}),
            d=>box(d.notesMasters[0],'ftr',{x:55*12700})];
        }
        case 'P100':{
          const fonts=majorLatin=>command('setSlideMasterFonts',{masterPartPath:deck.masters[0].partPath,fonts:{majorLatin}});
          return [()=>fonts('Cambria'),()=>at(address(256,4),'formatTextRange',{range:{start:0,end:6},style:{fontFamily:'Times New Roman'}}),
            ()=>fonts('Verdana')];
        }
        case 'P087':{
          const masterPartPath=deck.masters[0].partPath;
          return [()=>command('setSlideMasterPalette',{masterPartPath,colors:{accent1:'#73412E'}}),
            ()=>({kind:'document.batch',commands:[
              command('setSlideLayout',{slideId:'261',layoutPartPath:'ppt/slideLayouts/slideLayout12.xml'}),
              command('setSlideBackground',{slideId:'261',background:{color:'#B9D4E3'}})]}),
            ()=>command('setSlideMasterFonts',{masterPartPath,fonts:{majorLatin:'Cambria'}})];
        }
        case 'P102':{
          const png=Buffer.from(original.readPreviewResource(before.fills[1].resourceId).bytes);
          const set=background=>command('setSlideBackgroundImage',{slideId:'256',background});
          return [()=>set({mimeType:'image/png',dataBase64:png.toString('base64'),mode:'stretch'}),
            ()=>command('setSlideBackground',{slideId:'258',background:{kind:'pattern',preset:'cross',foreground:{color:'#74395A'},background:{color:'#E9F2DD'}}}),
            ()=>set({mode:'tile',tile:{scaleX:85,scaleY:75,offsetX:12700,offsetY:25400,alignment:'tl',flip:'none'}})];
        }
        case 'P107':{
          const x=deck.slideSize.width/4,y=deck.slideSize.height/4;
          return [()=>command('addTextShape',{slideId:'256',bounds:{x,y,width:x,height:y},paragraphs:[{runs:[{text:'M-P107-A'}]}]}),
            ()=>command('addSlide',{position:1,layoutPartPath:deck.slides[0].layout.partPath,sectionId:null}),
            d=>text(d,256,d.slides[0].elements[0].id,'M-P107-C Ready')];
        }
        case 'P049':{
          const {x,y}=before.bounds;
          return [d=>move(d,'256','3',{x:x+127000}),()=>at(address(257,5),'setTableCellCharacters',{
            cellId:'5:cell:1:0',replacements:[{paragraphIndex:0,runIndex:0,expected:'North Pier',text:'M-P049-B'}]}),
            d=>move(d,'256','3',{y:y+63500})];
        }
        case 'P056':return [d=>command('setViewProperties',{guides:guide(d,0,270)}),d=>move(d,'256','5',{x:270*12700}),
          d=>command('setViewProperties',{guides:guide(d,1,108)})];
        case 'P057':return [()=>({kind:'document.batch',commands:[at(address(256,4),'setShapeAction',{action:{kind:'slide',targetSlideId:'257'}}),change('257',2)]}),
          d=>text(d,257,2,titles.P057),d=>text(d,256,4,'M-P057-C Open control room')];
        case 'P060':return [d=>text(d,256,2,titles.P060),d=>setNotes(d,'256',code),d=>text(d,256,2,'M-P060-C Calibration window confirmed')];
        case 'P088':return [()=>change('256',1),d=>text(d,257,2,titles.P088),d=>text(d,256,2,'M-P088-C Maintenance confirmed')];
        case 'P103':return [()=>command('setSlideFooter',{slideId:'256',showNumber:true}),d=>setNotes(d,'256',code),
          ()=>command('setSlideFooter',{slideId:'257',showNumber:true})];
        case 'P120':{
          const masterPartPath=deck.masters[2].partPath;
          const fonts=majorLatin=>command('setSlideMasterFonts',{masterPartPath,fonts:{majorLatin}});
          return [()=>fonts('Cambria'),d=>at(address(259,4),'setShapeTransform',{bounds:{...children(d)[0].bounds,x:children(d)[0].bounds.x+127000}}),()=>fonts('Verdana')];
        }
      }
    };
    return {actions:plan(),observe(d,n){
      const live=observePage(code,d);
      if(!n)return live;
      switch(code){
        case 'P089':{
          const expected=structuredClone(before);
          const footer=expected.notes.find(([id])=>id==='6')[2];
          footer.width=245*12700;
          if(n>=2)expected.handout.find(([id])=>id==='3')[2].x=300*12700;
          if(n===3)footer.x=55*12700;
          assert.deepEqual(live,expected);break;
        }
        case 'P100':{
          assert.equal(live.fonts[0].majorLatin,n===3?'Verdana':'Cambria');
          assert.deepEqual(live.fonts[1],before.fonts[1]);assert.deepEqual(live.body[1],before.body[1]);
          if(n===1)assert.deepEqual(live.body,before.body);
          else{
            assert.deepEqual(live.body[0].map(r=>r[0]),['Intake',' / control desk']);
            assert.equal(live.body[0][0][1],'Times New Roman');assert.equal(live.body[0][1][1],'Arial');
          }
          break;
        }
        case 'P087':{
          assert.deepEqual(live.accent,['#73412E',before.accent[1]]);
          assert.deepEqual(live.masters.slice(0,5),before.masters.slice(0,5));
          assert.deepEqual(d.masters[1].theme,deck.masters[1].theme);
          assert.equal(d.masters[0].theme.fonts.majorLatin,n===3?'Cambria':deck.masters[0].theme.fonts.majorLatin);
          if(n>=2){assert.equal(live.masters[5],d.masters[1].partPath);assert.equal(live.local.color,'#B9D4E3')}
          break;
        }
        case 'P102':{
          const {fills}=live;
          assert.deepEqual(fills.slice(3),before.fills.slice(3));assert.deepEqual(fills[1],before.fills[1]);
          assert.notEqual(fills[0].resourceId,before.fills[0].resourceId);
          assert.equal(fills[0].mode,n===3?'tile':'stretch');
          if(n===3)assert.deepEqual(fills[0].tile,{scaleX:85,scaleY:75,offsetX:12700,offsetY:25400,alignment:'tl',flip:'none'});
          assert.deepEqual(fills[2],n>=2?{...before.fills[2],foreground:{color:'#74395A'}}:before.fills[2]);break;
        }
        case 'P107':{
          assert.deepEqual(live.ids,n>=2?['256','257']:['256']);
          for(const owner of live.owners)assert.deepEqual(owner,before.owners[0]);
          assert.equal(live.boxes[0].length,1);assert.equal(live.boxes[0][0][2],n===3?'M-P107-C Ready':'M-P107-A');
          if(n>=2)assert.deepEqual(live.boxes[1],[]);break;
        }
        case 'P049':{
          const {x,y}=before.bounds;
          assert.equal(live.paper.width*3,live.paper.height*4);
          assert.deepEqual(live.bounds,{...before.bounds,x:x+127000,y:y+(n===3?63500:0)});
          assert.ok(live.bounds.x+live.bounds.width<live.paper.width);
          const table=structuredClone(before.table);if(n>=2)table[1][0]='M-P049-B';
          assert.deepEqual(live.table,table);break;
        }
        case 'P056':{
          const {view,bounds}=live;
          const expected=guide(deck,0,270);if(n===3)expected[1]={...expected[1],position:108*12700};
          assert.deepEqual(view,{...before.view,guides:expected});
          assert.deepEqual(bounds,n>=2?{...before.bounds,x:expected[0].position}:before.bounds);break;
        }
        case 'P057':assert.deepEqual(live,{order:['256','258','257'],target:'257',title:n>=2?titles.P057:before.title,
          caption:n===3?'M-P057-C Open control room':before.caption});break;
        case 'P060':assert.deepEqual(live,{heading:n===3?'M-P060-C Calibration window confirmed':titles.P060,
          notes:n>=2?notes(deck,'256',code):before.notes,sections:before.sections});break;
        case 'P088':
          assert.deepEqual(live.order,['257','256',...before.order.slice(2)]);
          assert.deepEqual(live.titles,[n===3?'M-P088-C Maintenance confirmed':before.titles[0],n>=2?titles.P088:before.titles[1]]);
          assert.deepEqual(live.bindings.slice().sort(),before.bindings.slice().sort());
          assert.deepEqual(d.attachedMetadata,deck.attachedMetadata);break;
        case 'P103':
          assert.deepEqual(live,{...before,numbers:[true,n===3,...before.numbers.slice(2)],notes:n>=2?notes(deck,'256',code):before.notes});
          assert.deepEqual(d.handoutMasters,deck.handoutMasters);break;
        case 'P120':{
          const expected=structuredClone(before);
          expected.fonts[2]={...expected.fonts[2],majorLatin:n===3?'Verdana':'Cambria'};
          if(n>=2)expected.members[0][1].x+=127000;
          assert.deepEqual(live,expected);break;
        }
      }
      return live;
    }};
  });
}
