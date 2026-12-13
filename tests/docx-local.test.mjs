import assert from 'node:assert/strict';
import { test } from 'node:test';
import { strToU8, unzipSync, zipSync, strFromU8 } from 'fflate';
import { createDocxDocumentSession as open } from '../packages/growth.document.docx/dist/engine/docxRuntime/session.js';
import { latexFromUnicode, unicodeFromLatex } from '../packages/document/dist/docx/equation-latex.js';
import { wordTableFormula, wordTableFormulaDetails } from '../packages/document/dist/docx/table-formula.js';

test('LaTeX input preserves supported equation structures and rejects unbalanced expressions',()=>{
  for (const eq of ['a/b','x^2','√(x)','s+(x+y)/2','(a+b)/(c-d)']) assert.equal(unicodeFromLatex(latexFromUnicode(eq)),eq);
  assert.throws(()=>unicodeFromLatex('\\frac{a}{b'));
  assert.throws(()=>unicodeFromLatex('\\unknown{x}'));
  assert.throws(()=>latexFromUnicode('\\matrix(1&2@3&4)'));
});

test('DOCX directional formulas use native table cells and bounded numeric formats',()=>{
  const rows = [['State','Amount',''],['a','1,234.50','1'],['b','-3','2'],['target','0','4'],['c','5','6']]
    .map((row,i)=>({cells:row.map((text,k)=>({blocks:[{type:'paragraph',id:i+'-'+k,text}]}))}));
  const evaluate = instruction => wordTableFormula([{type:'table',rows}],'3-1',instruction);
  assert.equal(evaluate('=SUM(ABOVE)'),'1231.5');
  assert.equal(evaluate('=SUM(ABOVE) \\# "#,##0.00"'),'1,231.50');
  assert.equal(evaluate('=SUM(ABOVE) \\* DBNUM2'),'壹仟贰佰叁拾壹元伍角');
  assert.equal(evaluate('=AVERAGE(ABOVE)'),'615.75');
  assert.equal(evaluate('=MAX(ABOVE)'),'1234.5');
  assert.equal(evaluate('=MIN(ABOVE)'),'-3');
  assert.equal(evaluate('=COUNT(LEFT)'),'0');
  assert.equal(evaluate('=SUM(BELOW)'),'5');
  assert.equal(evaluate('=SUM(RIGHT)'),'4');
  assert.equal(evaluate('=SUM(A1:A99)'),undefined);
  assert.deepEqual(wordTableFormulaDetails([{type:'table',rows}],'3-1','=SUM(ABOVE)'),
    {target:'B4',range:'B1:B3',numeric:2,blank:0,text:1,result:'1231.5'});
  assert.deepEqual(wordTableFormulaDetails([{type:'table',rows}],'1-2','=SUM(ABOVE)'),
    {target:'C2',range:'C1:C1',numeric:0,blank:1,text:0,result:undefined});
  rows[1].cells[0].colSpan=2;
  assert.equal(evaluate('=SUM(ABOVE)'),undefined);
});


test('DOCX keeps the explicit body level outside navigation, including after undo and reopen',()=>{
  const session=open('outline.docx',documentBytes());
  const paragraphId=session.ast().word.blocks[0].id;
  const assign=outlineLevel=>session.apply({kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{outlineLevel}});
  const levels=s=>(s.ast().word.outline??[]).map(h=>h.level);
  assign(8);
  assert.deepEqual(levels(session),[8]);
  assign(9);
  assert.deepEqual(levels(session),[]);
  session.undo();
  assert.deepEqual(levels(session),[8]);
  session.redo();
  const reopened=open('outline.docx',session.serialize());
  assert.equal(reopened.ast().word.blocks[0].outlineLevel,9);
  assert.deepEqual(levels(reopened),[]);
});

function documentBytes(extra = '') {
  const body = ['a中国def','ghi','jkl','mno'].map((text,index)=>
    '<w:p w14:paraId="1000000'+index+'"><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>'+
    '<w:r><w:rPr>'+(index===0?'<w:b/>':'')+'</w:rPr><w:t>'+text+'</w:t></w:r></w:p>').join('');
  return zipSync({
    '[Content_Types].xml':strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+
      '<Default Extension="xml" ContentType="application/xml"/>'+
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
    '_rels/.rels':strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'),
    'word/document.xml':strToU8('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '+
      'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>'+body+extra+'<w:sectPr/></w:body></w:document>'),
  });
}
const documentSession = () => open('edits.docx', documentBytes());
const reload = session => open('saved.docx',session.serialize()).ast().word;
const textOf = word => word.blocks.map(p=>p.text);

test('DOCX comment-only protection rejects text and rolls back a mixed batch',()=>{
  const s=open('comments.docx',documentBytes(),{clock:{now:()=>new Date('2026-12-13T00:00:00Z')}});
  const paragraphId=s.ast().word.blocks[0].id;
  const add={kind:'word.addComment',startParagraphId:paragraphId,endParagraphId:paragraphId,
    startOffset:0,endOffset:1,author:'Editor',text:'Check this'};
  const edit={kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:1,text:'Z'};
  s.apply({kind:'word.setDocumentProtection',protection:{edit:'comments',enforcement:true,formatting:false}});
  assert.throws(()=>s.apply({kind:'document.batch',commands:[add,edit]}),/批注/u);
  assert.equal(s.ast().word.comments.length,0);
  assert.throws(()=>s.apply({kind:'word.setTrackChanges',enabled:true}),/批注/u);
  s.apply(add);
  assert.equal(reload(s).comments[0].text,add.text);
  assert.equal(reload(s).blocks[0].text,'a中国def');
  s.apply({kind:'word.setDocumentProtection',protection:null});
  s.apply(edit);
  assert.equal(reload(s).blocks[0].text,'Z中国def');
});

test('DOCX forced revisions record native insertions without changing the prior tracking preference',()=>{
  for (const enabled of [false,true]) {
    const s=documentSession();
    if (enabled) s.apply({kind:'word.setTrackChanges',enabled});
    s.apply({kind:'word.setDocumentProtection',protection:{edit:'trackedChanges',enforcement:true,formatting:false}});
    assert.equal(reload(s).trackChanges,true);
    const paragraphId=s.ast().word.blocks[1].id;
    const write={kind:'word.setParagraph',paragraphId,runs:[{text:'ghiX'}],revisionAuthor:'Editor',revisionDate:'2026-12-13T00:00:00Z'};
    assert.throws(()=>s.apply({kind:'word.setTrackChanges',enabled:false}),/强制修订/u);
    assert.throws(()=>s.apply({...write,materializeDirect:true}),/强制修订/u);
    s.apply(write);
    const revised=reload(s);
    assert.equal(revised.revisions[0].type,'insert');
    assert.equal(revised.revisions[0].text,'X');
    assert.throws(()=>s.apply({kind:'word.resolveRevision',revisionId:revised.revisions[0].id,resolution:'accept'}),/强制修订/u);
    s.undo();
    assert.equal(s.ast().word.revisions.length,0);
    s.redo();
    s.apply({kind:'word.setDocumentProtection',protection:null});
    assert.equal(reload(s).trackChanges,enabled);
  }
});
const move = {kind:'word.moveText',startParagraphId:'word:para:10000000',endParagraphId:'word:para:10000001',
  startOffset:1,endOffset:2,targetParagraphId:'word:para:10000003',targetOffset:1,newParagraphIds:['word:para:11223344']};

test('DOCX AutoFit preserves proportions and table margins remain independent of local overrides',()=>{
  const content='<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>'+
    '<w:tblGrid><w:gridCol w:w="1200"/><w:gridCol w:w="3600"/></w:tblGrid>'+
    '<w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>'+
    '<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>';
  const s=open('widths.docx',documentBytes(content));
  const table=(word=s.ast().word)=>word.blocks.find(b=>b.type==='table');
  const tableId=table().id,cellId=table().rows[0].cells[0].id;
  const applyMargins=margins=>s.apply({kind:'word.setTableCellProperties',tableId,cellId,properties:{margins}});
  applyMargins({left:8});
  s.apply({kind:'word.setTableProperties',tableId,properties:{cellMargins:{left:5,top:6}}});
  const left=()=>table().rows[0].cells.map(c=>c.margins.left);
  assert.deepEqual(left(),[8,5]);
  const projected=()=>table(s.preview({}).word);
  assert.deepEqual(projected().directTableProperties.cellMargins,{left:5,top:6});
  assert.deepEqual(projected().rows[0].cells[0].directCellProperties.margins,{left:8});
  applyMargins(null);
  assert.equal(projected().rows[0].cells[0].directCellProperties?.margins,undefined);
  assert.deepEqual(left(),[5,5]);
  s.undo();
  assert.deepEqual(left(),[8,5]);
  s.redo();
  const fit=mode=>s.apply({kind:'word.autoFitTable',tableId,mode,measuredColumns:[60,180]});
  fit('window');
  const proportional=table(reload(s));
  assert.deepEqual(proportional.width,{type:'percent',value:100});
  assert.deepEqual(proportional.rows.flatMap(r=>r.cells.map(c=>c.width.value)),[25,75,100]);
  assert.equal(proportional.rows[0].cells[0].margins.top,6);
  fit('contents');
  assert.ok(table().rows.every(r=>r.cells.every(c=>c.width.type==='auto')));
  fit('fixed');
  assert.deepEqual(table(reload(s)).columnWidths,[60,180]);
  assert.equal(table().layout,'fixed');
  assert.throws(()=>s.apply({kind:'word.autoFitTable',tableId,mode:'fixed',measuredColumns:[0,180]}),/entire table/u);
});

test('cross-references preserve the insertion format and resolve number context, direction and hyperlinks',()=>{
  const s=documentSession();
  const ids=s.ast().word.blocks.map(b=>b.id);
  const levels=Array.from({length:9},(_,i)=>({format:'decimal',pattern:'%'+(i+1)+'.',start:1,restart:i,suffix:'tab',indent:(i+1)*24,hanging:18}));
  s.apply({kind:'word.editList',action:'set',scope:'selected',listType:'number',levels,startParagraphId:ids[0],endParagraphId:ids[3]});
  for(const i of [1,2,2,3]) s.apply({kind:'word.editList',action:'level',delta:1,startParagraphId:ids[i],endParagraphId:ids[i]});
  s.apply({kind:'word.insertBookmark',name:'_RefExample',startParagraphId:ids[2],endParagraphId:ids[2],startOffset:0,endOffset:3});
  const insert=(destination,code,result='?')=>s.apply({kind:'word.insertField',representation:'simple',paragraphId:ids[destination],offset:1,instruction:code,result});
  insert(0,'REF _RefExample \\h');
  insert(0,'REF _RefExample \\p','下方');
  insert(0,'PAGEREF _RefExample \\h');
  insert(0,'REF _RefExample \\r');
  insert(0,'REF _RefExample \\n');
  insert(0,'REF _RefExample \\w');
  const refresh=()=>s.apply({kind:'word.refreshFields',pagination:{paragraphs:{[ids[2]]:{label:'IV'}}}});
  refresh();
  const values=()=>reload(s).blocks.find(b=>b.id===ids[0]).runs.filter(r=>r.field);
  assert.deepEqual(values().map(r=>r.text),['1.1.1','1','1.1','IV','下方','jkl']);
  assert.deepEqual(values().map(r=>r.href),[undefined,undefined,undefined,'#_RefExample',undefined,'#_RefExample']);
  assert.ok(values().every(r=>r.directFormat.bold===true));
  s.apply({kind:'word.moveParagraphs',paragraphIds:[ids[2]],targetParagraphId:ids[0],position:'before'});
  refresh();
  assert.equal(values()[4].text,'上方');
  s.undo();
  assert.equal(values()[4].text,'下方');
  s.redo();
  assert.equal(values()[4].text,'上方');
});

test('changing selected list levels preserves later unselected counters across undo and reopen',()=>{
  const s=documentSession();
  const ids=s.ast().word.blocks.map(b=>b.id);
  const levels=Array.from({length:9},(_,i)=>({format:'decimal',pattern:'%'+(i+1)+'.',start:1,restart:i,suffix:'tab',indent:(i+1)*24,hanging:18}));
  const base={kind:'word.editList',action:'set',scope:'selected',listType:'number',levels};
  s.apply({...base,startParagraphId:ids[0],endParagraphId:ids[3]});
  const labels=()=>reload(s).blocks.map(p=>p.listMarker.text);
  assert.deepEqual(labels(),['1.','2.','3.','4.']);
  s.apply({...base,startParagraphId:ids[1],endParagraphId:ids[1],
    levels:levels.map(l=>({...l,format:'upperLetter'}))});
  assert.deepEqual(labels(),['1.','A.','3.','4.']);
  const after=reload(s).blocks;
  assert.equal(after[2].numberingId,after[3].numberingId);
  assert.notEqual(after[2].numberingId,after[1].numberingId);
  s.undo();
  assert.deepEqual(labels(),['1.','2.','3.','4.']);
  s.redo();
  assert.deepEqual(labels(),['1.','A.','3.','4.']);
});

test('pasted list levels stay local to the selected paragraphs across undo and reopen',()=>{
  const s=documentSession();
  const levels=Array.from({length:9},(_,i)=>({format:'decimal',pattern:'%'+(i+1)+'.',start:1,restart:i,suffix:'tab',indent:(i+1)*24,hanging:18}));
  const item={kind:'word.editList',action:'set',scope:'selected',listType:'number',
    startParagraphId:move.startParagraphId,endParagraphId:move.endParagraphId,levels,paragraphLevels:[0,2]};
  for (const paragraphLevels of [[0],[0,-1],[0,9],[0,0.5]]) assert.throws(()=>s.apply({...item,paragraphLevels}),/paragraph list levels/u);
  assert.throws(()=>s.apply({...item,scope:'following'}),/paragraph list levels/u);
  s.apply(item);
  const check=()=>{
    const blocks=reload(s).blocks;
    assert.deepEqual(blocks.map(p=>p.numberingLevel),[0,2,undefined,undefined]);
    assert.equal(blocks[0].numberingId,blocks[1].numberingId);
  };
  check();s.undo();assert.ok(s.ast().word.blocks.every(p=>!p.numberingId));s.redo();check();
});

test('typing at the start of a split paragraph uses the adjacent linked run style without extending the link',()=>{
  const s=open('boundary.docx',documentBytes('<w:p w14:paraId="10000005"><w:r><w:t>Start</w:t></w:r>'+
    '<w:hyperlink w:anchor="Point"><w:r><w:rPr><w:i/><w:sz w:val="26"/></w:rPr><w:t>Gauge</w:t></w:r></w:hyperlink>'+
    '<w:r><w:rPr><w:color w:val="175781"/><w:sz w:val="24"/></w:rPr><w:t>End</w:t></w:r></w:p>'));
  s.apply({kind:'word.splitAtSelection',paragraphId:'word:para:10000005',startOffset:5,endOffset:5,expectedLength:13});
  const paragraphId=s.ast().word.blocks.at(-1).id;
  s.apply({kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:0,text:'继续',expectedLength:8});
  const check=()=>{
    const [typed,link,last]=reload(s).blocks.at(-1).runs;
    assert.equal(typed.text,'继续');
    assert.equal(typed.italic,true);
    assert.equal(typed.fontSize,13);
    assert.equal(typed.href,undefined);
    assert.equal(link.href,'#Point');
    assert.equal(link.text,'Gauge');
    assert.equal(last.fontSize,12);
  };
  check();
  s.undo();
  assert.equal(reload(s).blocks.at(-1).text,'GaugeEnd');
  s.redo();
  check();
});

test('typing inside a link preserves a single formatted link, bookmarks and protected objects',()=>{
  const destination='<w:p w14:paraId="10000004"><w:bookmarkStart w:id="1" w:name="Point"/>'+
    '<w:r><w:t>A</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>';
  const link=content=>'<w:p w14:paraId="10000005"><w:hyperlink w:anchor="Point">'+content+'</w:hyperlink></w:p>';
  const s=open('link.docx',documentBytes(destination+link('<w:r><w:rPr><w:i/></w:rPr><w:t>WXYZ</w:t></w:r>')));
  const edit={kind:'word.editTextSelection',paragraphId:'word:para:10000005',startOffset:1,endOffset:3,text:'新',expectedLength:4};
  const xml=()=>strFromU8(unzipSync(s.serialize())['word/document.xml']);
  const check=expected=>{
    const p=reload(s).blocks.at(-1);
    assert.equal(p.text,expected);
    assert.equal(p.runs.filter(r=>r.href==='#Point' && r.italic).map(r=>r.text).join(''),expected);
    assert.equal(xml().match(/<w:hyperlink\b/gu)?.length,1);
  };
  assert.throws(()=>s.apply({...edit,expectedLength:5}),/paper positions/u);
  s.apply(edit);check('W新Z');
  s.undo();check('WXYZ');
  s.redo();check('W新Z');
  s.apply({...edit,expectedLength:3,endOffset:1,text:'字'});check('W字新Z');
  s.apply({...edit,text:''});check('WZ');
  s.apply({kind:'word.joinParagraphs',paragraphId:'word:para:10000004',nextParagraphId:edit.paragraphId});
  assert.equal(reload(s).blocks.at(-1).text,'AWZ');
  assert.match(xml(),/<w:bookmarkStart[^>]*w:name="Point".*<w:bookmarkEnd.*<w:hyperlink[^>]*w:anchor="Point"/su);
  const field=open('field.docx',documentBytes(destination+link('<w:fldSimple w:instr="PAGE"><w:r><w:t>WXYZ</w:t></w:r></w:fldSimple>')));
  assert.throws(()=>field.apply(edit),/object/u);
  assert.equal(reload(field).blocks.at(-1).text,'WXYZ');
});

test('replacing bookmarked text in indented XML leaves the new text inside the bookmark',()=>{
  const s=open('indent.docx',documentBytes('<w:p w14:paraId="10000004">\n  <w:bookmarkStart w:id="1" w:name="Subject"/>\n  '+
    '<w:hyperlink w:anchor="Point"><w:r><w:t>ABC</w:t></w:r></w:hyperlink>\n  <w:bookmarkEnd w:id="1"/>\n</w:p>'));
  const edit={kind:'word.editTextSelection',paragraphId:'word:para:10000004',expectedLength:3,startOffset:0,endOffset:3,text:'替换'};
  s.apply(edit);
  assert.equal(reload(s).blocks.at(-1).text,'替换');
  assert.match(strFromU8(unzipSync(s.serialize())['word/document.xml']),
    /<w:bookmarkStart[^>]*w:name="Subject".*<w:hyperlink[^>]*w:anchor="Point".*替换.*<w:bookmarkEnd/su);
  s.apply({...edit,expectedLength:2,startOffset:2,endOffset:2,text:'。'});
  assert.equal(reload(s).blocks.at(-1).text,'替换。');
  assert.equal(reload(s).blocks.at(-1).runs.at(-1).href,undefined);
});

test('pasted links keep their run formatting through a paragraph split and every history step',()=>{
  const s=documentSession();
  const paragraphId=move.startParagraphId;
  const href='https://example.org/log';
  const change={kind:'word.editTextSelection',paragraphId,startOffset:1,endOffset:3,styleMode:'source',
    runs:[{text:'前文\n'},{text:'记录',href,format:{italic:true}}]};
  const split={kind:'word.splitAtSelection',paragraphId,startOffset:3,endOffset:4,newParagraphId:'word:para:22334455'};
  const before=textOf(s.ast().word);
  s.apply({kind:'document.batch',commands:[change,split]});
  const check=()=>{
    const doc=reload(s);
    assert.deepEqual(textOf(doc).slice(0,2),['a前文','记录def']);
    const link=doc.blocks[1].runs[0];
    assert.equal(link.href,href);
    assert.equal(link.italic,true);
  };
  check();s.undo();assert.deepEqual(textOf(s.ast().word),before);s.redo();check();
  s.apply({kind:'word.editTextSelection',paragraphId:split.newParagraphId,startOffset:0,endOffset:1,text:''});
  assert.equal(reload(s).blocks[1].runs[0].href,href);
  assert.throws(()=>s.apply({...change,runs:[{text:'ignored',href:'file:///example.txt'}]}));
});

test('DOCX drag keeps run formatting and does not count paragraph tab stops as text',()=>{
  for (const copy of [false,true]) {
    const s=documentSession(),before=textOf(s.ast().word);
    s.apply({...move,copy});
    const expected=[...(copy?['a中国def','ghi']:['ai']),'jkl','m中国def','ghno'];
    const saved=reload(s);
    assert.deepEqual(textOf(saved),expected);
    assert.equal(saved.blocks.at(-2).runs.find(r=>r.text==='中国def').bold,true);
    assert.equal(saved.blocks.at(-1).paragraphFormat.tabStops.length,1);
    s.undo();assert.deepEqual(textOf(s.ast().word),before);
    s.redo();assert.deepEqual(textOf(s.ast().word),expected);
  }
});

test('DOCX drag rejects its own source, including the two edges and the interior',()=>{
  for (const [targetParagraphId,targetOffset] of [[move.startParagraphId,1],[move.endParagraphId,1],[move.endParagraphId,2]]) {
    const s=documentSession(),before=textOf(s.ast().word);
    assert.throws(()=>s.apply({...move,targetParagraphId,targetOffset}));
    assert.deepEqual(textOf(s.ast().word),before);
  }
});

test('DOCX column-relative and line-relative units round trip and clear when switching to points',()=>{
  const s=documentSession();
  const set=paragraphFormat=>s.apply({kind:'word.setParagraphFormat',paragraphId:move.startParagraphId,paragraphFormat});
  set({firstLineIndent:22,firstLineChars:2,spaceBeforeLines:1.5,spaceBefore:19.8,spaceAfter:9,lineRule:'auto',lineSpacing:1.18});
  let f=reload(s).blocks[0].paragraphFormat;
  assert.equal(f.firstLineChars,2);
  assert.equal(f.spaceBeforeLines,1.5);
  assert.ok(Math.abs(f.lineSpacing-1.18)<.003);
  set({hangingIndent:18,spaceBefore:4,lineRule:'exact',lineSpacing:20});
  f=reload(s).blocks[0].paragraphFormat;
  assert.equal(f.hangingIndent,18);
  assert.equal(f.spaceBefore,4);
  assert.equal(f.firstLineChars,undefined);
  assert.equal(f.spaceBeforeLines,undefined);
  assert.equal(f.spaceAfter,9);
  assert.equal(f.lineSpacing,20);
});

test('DOCX stale replacement aborts the complete edit and keeps the original text',()=>{
  const s=documentSession(),before=textOf(s.ast().word);
  const ranges=[{paragraphId:move.startParagraphId,startOffset:1,endOffset:3,expected:'中国'},
    {paragraphId:move.endParagraphId,startOffset:0,endOffset:2,expected:'XX'}];
  assert.throws(()=>s.apply({kind:'word.replaceFoundRanges',ranges,replacement:'替换'}));
  assert.deepEqual(textOf(s.ast().word),before);
});

test('DOCX imported content keeps the destination section and allocates distinct paragraph IDs',()=>{
  const s=documentSession(),before=s.ast().word;
  s.apply({kind:'word.insertDocumentContent',base64:Buffer.from(documentBytes()).toString('base64'),afterParagraphId:move.startParagraphId});
  const saved=reload(s);
  assert.deepEqual(textOf(saved).slice(1,5),textOf(before));
  assert.equal(new Set(saved.blocks.map(p=>p.id)).size,8);
  assert.equal(saved.sections.length,before.sections.length);
  s.undo();assert.deepEqual(textOf(s.ast().word),textOf(before));
});

test('DOCX shape edits preserve sibling transforms and positions in native groups',()=>{
  const s=documentSession();
  for (const [i,geometry] of ['ellipse','diamond','rightArrow'].entries()) s.apply({
    kind:'word.insertShape',geometry,placement:'floating',afterParagraphId:'word:para:1000000'+i,
    horizontalOffset:[10,45,160][i],verticalOffset:30+i*45,width:30,height:32,
  });
  const drawingIds=s.ast().word.blocks.filter(b=>b.drawingKind==='shape').map(b=>b.drawingId);
  assert.equal(drawingIds.length,3);
  s.apply({kind:'word.groupShapes',drawingIds});
  const group=word=>word.blocks.find(b=>b.drawingKind==='shape-group');
  const drawingId=group(s.ast().word).drawingId;
  const op=(operation,ids)=>s.apply({kind:'word.transformGroupMembers',drawingId,drawingIds:ids,operation});
  op('clockwise',[drawingIds[0]]);
  op('distributeX',drawingIds);
  const children=group(reload(s)).group.items[0].items;
  assert.deepEqual(children.map(c=>c.rotation),[90,0,0]);
  assert.equal(children[1].x,(children[0].x+children[2].x)/2);
  assert.throws(()=>op('distributeX',drawingIds.slice(0,2)));
  assert.throws(()=>op('clockwise',['foreign']));
  assert.match(strFromU8(unzipSync(s.serialize())['word/document.xml']),/rot="5400000"/u);
});
