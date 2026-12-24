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
import {test} from 'node:test';
import {strToU8, unzipSync, zipSync, strFromU8} from 'fflate';
import {createDocxDocumentSession as open} from '../packages/growth.document.docx/dist/engine/docxRuntime/session.js';

function fixture(crossing=false) {
  const word='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const rels=xml=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+xml+'</Relationships>';
  const xml={};
  const built=(name,type,body)=>{xml['word/'+name+'.xml']='<w:'+type+' xmlns:w="'+word+'" xmlns:r="'+rel+'">'+body+'</w:'+type+'>'};
  xml['_rels/.rels']=rels('<Relationship Id="r1" Type="'+rel+'/officeDocument" Target="word/document.xml"/>');
  xml['word/_rels/document.xml.rels']=rels(['header1','footer1'].map(name=>'<Relationship Id="'+name+'" Type="'+rel+'/'+name.slice(0,-1)+'" Target="'+name+'.xml"/>').join(''));
  xml['[Content_Types].xml']='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+
    '<Default Extension="xml" ContentType="application/xml"/>'+['document','header1','footer1'].map(name=>
      '<Override PartName="/word/'+name+'.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.'+
      (name==='document'?'document.main':name.slice(0,-1))+'+xml"/>').join('')+'</Types>';
  const text=s=>'<w:r><w:t>'+s+'</w:t></w:r>';
  const field=(s,lock='')=>'<w:fldSimple w:instr=" '+s+' "'+lock+'>'+text('9')+'</w:fldSimple>';
  built('header1','hdr','<w:p>'+text('Heading 9')+field('PAGE')+field('NUMPAGES')+'</w:p>');
  built('footer1','ftr','<w:p>'+text('Footer 9')+field('PAGE')+field('PAGE',' w:fldLock="1"')+'</w:p>');
  const section=(i,extra='')=>'<w:sectPr>'+extra+'<w:pgSz w:w="'+(11000+i*1000)+'" w:h="15000"/><w:pgNumType w:start="'+(10+i)+'"/></w:sectPr>';
  const p=(i,layout,mark='')=>'<w:p w14:paraId="1000000'+i+'" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">'+
    (layout?'<w:pPr>'+layout+'</w:pPr>':'')+mark+text('Section '+i)+'</w:p>';
  built('document','document','<w:body>'+p(0,section(0,'<w:headerReference w:type="default" r:id="header1"/>'),crossing?'<w:bookmarkStart w:id="42" w:name="span"/>':'')+
    p(1,section(1,'<w:footerReference w:type="default" r:id="footer1"/>'),crossing?'<w:bookmarkEnd w:id="42"/>':'')+
    p(2)+section(2)+'</w:body>');
  return open('test.docx',zipSync(Object.fromEntries(Object.entries(xml).map(([k,v])=>[k,strToU8(v)]))));
}
const reload=s=>open('saved.docx',s.serialize()).ast().word;
const describe=w=>[w.blocks.map(b=>b.text),w.sections.map(s=>s.pageLayout.pageNumberStart)];
const id='word:section:1';

test('DOCX delete a whole section keeps surrounding bodies, numbering and inherited stories',()=>{
  const s=fixture();
  const before=describe(s.ast().word);
  assert.throws(()=>s.apply({kind:'word.deleteSection',sectionId:'word:section:0'}));
  s.apply({kind:'word.deleteSection',sectionId:id});
  const saved=reload(s);
  assert.deepEqual(describe(saved),[['Section 0','Section 2'],[10,12]]);
  assert.ok(saved.sections[1].footers.some(f=>f.blocks.some(p=>p.text.includes('Footer 9'))));
  s.undo();assert.deepEqual(describe(reload(s)),before);
  s.redo();assert.deepEqual(describe(reload(s)),describe(saved));
  s.apply({kind:'word.deleteSection',sectionId:id});
  assert.deepEqual(describe(reload(s)),[['Section 0'],[10]]);
  s.undo();assert.deepEqual(describe(reload(s)),describe(saved));
});

test('DOCX removing just a break keeps both texts and uses the next page layout',()=>{
  const s=fixture();
  s.apply({kind:'word.deleteSectionBreak',sectionId:id});
  assert.deepEqual(describe(reload(s)),[['Section 0','Section 1','Section 2'],[10,12]]);
  const crossing=fixture(true);
  const before=describe(crossing.ast().word);
  assert.throws(()=>crossing.apply({kind:'word.deleteSection',sectionId:id}),/crosses/);
  assert.deepEqual(describe(reload(crossing)),before);
});

test('DOCX page format, continuation and vertical alignment affect only the requested section',()=>{
  const s=fixture();
  const attrs=w=>w.sections.map(x=>[x.pageLayout.pageNumberFormat,x.pageLayout.verticalAlignment,x.pageLayout.pageNumberStart]);
  const before=attrs(s.ast().word);
  s.apply({kind:'word.setSectionLayout',sectionId:id,pageNumberFormat:'upperRoman',pageNumberStart:null,verticalAlignment:'center'});
  const expected=[before[0],['upperRoman','center',undefined],before[2]];
  assert.deepEqual(attrs(s.ast().word),expected);
  assert.deepEqual(attrs(reload(s)),expected);
  s.undo();assert.deepEqual(attrs(reload(s)),before);
  s.redo();assert.deepEqual(attrs(reload(s)),expected);
  assert.throws(()=>s.apply({kind:'word.setSectionLayout',sectionId:id,pageNumberFormat:'bogus'}));
});

test('DOCX global PAGE removal keeps NUMPAGES, literal numbers, field locks and links',()=>{
  const s=fixture();
  const parts=()=>unzipSync(s.serialize());
  const stories=()=>['header1','footer1'].map(name=>strFromU8(parts()['word/'+name+'.xml']));
  const links=w=>w.sections.map(x=>[...x.headers,...x.footers].map(f=>[f.type,f.inherited,f.partPath]));
  const before=links(s.ast().word);
  const count=()=>stories().map(text=>[...text.matchAll(/instr=" PAGE "/g)].length);
  assert.deepEqual(count(),[1,2]);
  s.apply({kind:'word.editPageStory',story:'header',type:'default',sectionId:id,action:'deletePageNumbers',scope:'document'});
  assert.deepEqual(links(reload(s)),before);
  assert.deepEqual(count(),[0,1]);
  assert.match(stories()[0],/Heading 9.*NUMPAGES/);
  assert.match(stories()[1],/Footer 9.*fldLock/);
  s.undo();assert.deepEqual(count(),[1,2]);
  s.redo();assert.deepEqual(count(),[0,1]);
});

test('DOCX bracketed automatic and custom note markers keep links through a two-way conversion',()=>{
  const s=fixture();
  const paragraphId=s.ast().word.blocks[0].id;
  const add=(noteType,text,offset,customMark)=>s.apply({kind:'word.insertNote',paragraphId,noteType,offset,brackets:true,customMark,text});
  add('footnote','foot',3);
  add('endnote','end',7,'※');
  const marks=w=>w.blocks[0].runs.filter(r=>r.noteReference).map(r=>[r.text,r.noteReference.noteType]);
  const before=reload(s);
  assert.deepEqual(marks(before),[['[]','footnote'],['[※]','endnote']]);
  assert.equal(before.footnotes[0].text,'foot');
  const swap={kind:'document.batch',commands:[
    {kind:'word.convertFootnoteToEndnote',noteId:before.footnotes[0].id},
    {kind:'word.convertEndnoteToFootnote',noteId:before.endnotes[0].id},
  ]};
  s.apply(swap);
  const after=reload(s);
  assert.deepEqual(marks(after),[['[]','endnote'],['[※]','footnote']]);
  assert.equal(after.endnotes[0].text,'foot');
  assert.match(after.footnotes[0].text,/end$/);
  s.undo(); assert.deepEqual(marks(reload(s)),marks(before));
  s.redo(); assert.deepEqual(marks(reload(s)),marks(after));
  for(const noteType of ['footnote','endnote']) s.apply({kind:'word.deleteNote',noteType,noteId:after[noteType+'s'][0].id});
  assert.equal(reload(s).blocks[0].text,'Section 0');
});

test('DOCX stock art widths, document border flags and theme slots survive a revision',()=>{
  const s=fixture();
  const initial=reload(s);
  const edges=Object.fromEntries(['top','bottom','left','right'].map(side=>[side,{style:'stars',size:15,color:'163452',space:6}]));
  const commands=[
    {kind:'word.setSectionLayout',sectionId:id,bordersDoNotSurroundHeader:true,bordersDoNotSurroundFooter:true,alignBordersAndEdges:true},
    {kind:'word.setSectionPageBorders',sectionId:id,borders:{edges,display:'firstPage',offsetFrom:'text',zOrder:'back'}},
    {kind:'word.setDocumentTheme',colorName:'Harbor',fontName:'Harbor',colors:{accent1:'14637D'},
      fonts:{major:{latin:'Cambria',ea:'宋体'},minor:{latin:'Calibri',ea:'宋体'}}},
  ];
  s.apply({kind:'document.batch',commands});
  const check=w=>{
    const borders=w.sections[1].pageLayout.pageBorders;
    assert.equal(borders.edges.top.sizeValue,15);
    assert.equal(borders.edges.top.style,'stars');
    assert.equal(borders.display,'firstPage');
    assert.equal(borders.zOrder,'back');
    assert.equal(w.sections[0].pageLayout.pageBorders,undefined);
    assert.equal(w.settings.flags.bordersDoNotSurroundHeader,true);
    assert.equal(w.settings.flags.bordersDoNotSurroundFooter,true);
    assert.equal(w.settings.flags.alignBordersAndEdges,true);
    assert.equal(w.themePalette.palette.accent1,'14637D');
    assert.equal(w.themePalette.colorName,'Harbor');
    assert.equal(w.themeFonts.major.latin,'Cambria');
  };
  check(reload(s));
  s.undo(); assert.deepEqual(reload(s).sections[1].pageLayout,initial.sections[1].pageLayout);
  s.redo(); check(reload(s));
});

test('DOCX picture watermark washout preserves original bytes and removes the unused media on deletion',()=>{
  const s=fixture();
  const base64='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jAFkAAAAASUVORK5CYII=';
  const marks=w=>w.sections.flatMap(section=>section.headers.flatMap(h=>h.watermarks??[]));
  const media=()=>Object.entries(unzipSync(s.serialize())).filter(([path])=>path.startsWith('word/media/'));
  s.apply({kind:'word.setSectionWatermark',watermark:'picture',base64,fileName:'pixel.png',mimeType:'image/png',
    width:140,height:125,opacity:63,washout:true});
  const saved=reload(s);
  assert.ok(marks(saved).length>0);
  assert.ok(marks(saved).every(mark=>mark.width===140 && mark.height===125 && mark.opacity===.63 && mark.washout));
  assert.ok(media().some(([,bytes])=>Buffer.from(bytes).toString('base64')===base64));
  s.undo(); assert.equal(marks(reload(s)).length,0);
  s.redo(); assert.equal(marks(reload(s)).length,marks(saved).length);
  s.apply({kind:'word.setSectionWatermark',watermark:'remove'});
  assert.equal(marks(reload(s)).length,0);
  assert.equal(media().length,0);
});

test('DOCX caption numbers use independent SEQ series even without visible labels or spaces',()=>{
  const session=fixture();
  const targets=session.ast().word.blocks.map(p=>p.id);
  const series=w=>w.blocks.filter(p=>p.styleId==='Caption').map(p=>p.text);
  const add=(i,label,format,extras={})=>session.apply({kind:'word.insertCaption',objectKind:'paragraph',
    paragraphId:targets[i],objectId:targets[i],label,format,...extras});
  add(0,'示意','ROMAN',{omitSpace:true});
  add(1,'表','ARABIC');
  const earlier=['示意I','表 1'];
  assert.deepEqual(series(reload(session)),earlier);
  add(2,'示意','ROMAN',{omitLabel:true,text:'总览'});
  const expected=[...earlier,'II — 总览'];
  assert.deepEqual(series(reload(session)),expected);
  session.undo();assert.deepEqual(series(reload(session)),earlier);
  session.redo();assert.deepEqual(series(reload(session)),expected);
  assert.throws(()=>add(1,'invalid label','ROMAN'));
});

test('DOCX manuscript grid changes are retained by the AST even when the writing direction is unchanged',()=>{
  const s=fixture();
  const read=w=>w.sections[1].pageLayout.grid;
  const manuscript={rows:24,columns:20,color:'297A56',previousOrientation:'portrait',previousDirection:'lrTb'};
  const grid={type:'linesAndChars',linePitch:22.5,characterSpace:4096,manuscript};
  const apply=grid=>s.apply({kind:'word.setSectionLayout',sectionId:id,grid});
  const before=read(s.ast().word);
  for(const invalid of [{rows:0},{columns:101},{color:'blue'},{previousDirection:'invalid'}]) {
    assert.throws(()=>apply({...grid,manuscript:{...manuscript,...invalid}}),/manuscript/);
  }
  assert.deepEqual(read(s.ast().word),before);
  apply(grid);
  assert.deepEqual(read(s.ast().word),grid);
  assert.deepEqual(read(reload(s)),grid);
  s.undo();
  assert.deepEqual(read(reload(s)),before);
  s.redo();
  assert.deepEqual(read(s.ast().word),grid);
  apply({type:'lines',linePitch:18});
  assert.deepEqual(read(reload(s)),{type:'lines',linePitch:18});
  s.undo();
  assert.deepEqual(read(reload(s)),grid);
});
