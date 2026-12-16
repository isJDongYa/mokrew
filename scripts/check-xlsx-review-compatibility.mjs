import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const {createXlsxDocumentSession:open,createEmptyXlsxDocumentSession:blank}=await import(pathToFileURL(
  join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
const {parseXlsxWorksheetModel}=await import(pathToFileURL(
  join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/worksheetModel.js')));
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const id='workbook:sheet:1';
const read=(s,scope,extra={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:id,...extra}}).xlsx;
const inspect=s=>s.readWorkbookView({view:'sheet-compatible-copy',inspect:true});
const ws=s=>s.ast().worksheets.get(id);
const review=s=>s.ast().preview.workbook.sheets[0].review;
const input=f=>readFileSync(join(fixtures,'xlsx-'+f+'.xlsx'));
const add=(s,cell,parentId)=>s.apply({kind:'sheet.addThreadedComment',sheetId:id,cell,parentId,
  text:'Local reply',createdAt:'2026-12-16T00:00:00Z',author:{displayName:'Local reviewer',userId:'local.private',providerId:'None'}});
const cases=[
  ['04-tables-validation-review','F4',2,1],
  ['56-notes-and-threaded-review','B8',3,3],
  ['67-soundings-extension-register','B6',1,1],
  ['78-native-paste-all','D3',2,2],
  ['101-harbor-linked-intake','B6',1,1],
];

function snapshot(s) {
  const rows=read(s,'objects',{limit:100}).items.filter(r=>r.kind==='threadedComment');
  const view=review(s);
  assert.doesNotMatch(JSON.stringify([rows,view.conversations]),/userId|providerId|local\.private/);
  assert.equal(rows.length,ws(s).threadedComments.length);
  const persons=new Map(ws(s).persons.map(p=>[p.id.toUpperCase(),p]));
  for (const thread of ws(s).reviewConversations) {
    const known=new Set();
    for (const m of thread.messages) {
      const row=rows.find(r=>r.id===m.id);
      assert.equal(m.author.displayName,persons.get(m.personId.toUpperCase()).displayName);
      if (m.parentId)assert.ok(known.has(m.parentId.toUpperCase()));
      known.add(m.id.toUpperCase());
      for(const obj of [row,read(s,'object',{query:m.id})]){
        assert.deepEqual([obj.id,obj.reference,obj.done,obj.author,obj.personId,obj.parentId],
          [m.id,thread.reference,thread.done,m.author.displayName,m.personId,m.parentId]);
        assert.doesNotMatch(JSON.stringify(obj),/userId|providerId|local\.private/);
      }
    }
  }
  return [ws(s).persons,ws(s).reviewConversations];
}
for(const [name,cell,count,authors] of cases)test('S-M17/S-M18 '+name,()=>{
  const bytes=input(name);
  const s=open(name+'.xlsx',bytes,{preview:true});
  try {
    const original=snapshot(s);
    const t=ws(s).reviewConversations[0],root=t.messages[0];
    assert.equal(t.reference,cell);
    const preview=inspect(s);
    assert.equal(preview.blocked,1);
    assert.deepEqual(preview.threadLoss,{threads:1,messages:count,authors,examples:[{sheetId:id,cell}]});
    assert.ok(preview.examples.includes(ws(s).name+'!'+cell));
    const all=[];
    let offset=0;
    do {
      const page=read(s,'compatibility',{scanLimit:3,limit:1,offset});
      all.push(...page.items);
      assert.ok(!page.truncated||page.nextOffset>offset);
      offset=page.nextOffset;
    } while(offset!=null);
    const risk=all.filter(r=>r.kind==='threadedComment');
    assert.deepEqual(risk.map(r=>[r.cell,r.messages,r.issues[0].risk]),[[cell,count,'thread-loss']]);
    assert.doesNotMatch(JSON.stringify(risk),/personId|userId|providerId|text/);
    const before=s.state();
    const approved={acceptFormulaTextChange:true,acceptCellImageConversion:true};
    for(const attempt of [()=>s.compile({target:'compatible-copy',...approved}),
        ()=>s.readWorkbookView({view:'sheet-compatible-copy',export:true,expected:preview.expected,...approved})]){
      assert.throws(attempt,e=>e.code==='XLSX_UNSAFE_COMPATIBLE_COPY'&&e.report.threadLoss.messages===count);
      assert.deepEqual(s.state(),before);
    }
    if(t.done){
      assert.throws(()=>add(s,cell,t.messages.at(-1).id),/Reopen/);
      assert.deepEqual(s.state(),before);
      s.apply({kind:'sheet.setThreadedCommentDone',sheetId:id,commentId:root.id,done:false});
    }
    add(s,cell,t.messages.at(-1).id);
    s.apply({kind:'sheet.setThreadedCommentDone',sheetId:id,commentId:root.id,done:true});
    assert.equal(inspect(s).threadLoss.messages,count+1);
    assert.equal(inspect(s).threadLoss.authors,authors+1);
    const changed=snapshot(s);
    assert.equal(changed[1][0].done,true);
    assert.equal(changed[1][0].messages.at(-1).parentId,t.messages.at(-1).id);
    s.undo(); s.undo(); if(t.done)s.undo();
    assert.deepEqual(snapshot(s),original);
    s.redo(); s.redo(); if(t.done)s.redo();
    for(const mode of ['incremental','full']){
      const out=s.compile({mode,inspectCompatibility:true});
      assert.equal(out.report.compatibility.threadLoss.messages,count+1);
      const reopened=open('result.xlsx',out.bytes,{preview:true});
      try {assert.deepEqual(snapshot(reopened),changed)} finally {reopened.close()}
    }
  }finally{s.close()}
});

test('Empty cells, multiple pages, two conversations with one author and a classic note',()=>{
  const s=blank('no-cells.xlsx');
  try {
    s.apply({kind:'sheet.setComment',sheetId:id,cell:'D9',text:{kind:'plain',text:'Legacy'},author:'Test'});
    assert.equal(inspect(s).blocked,0);
    assert.ok(s.compile({target:'compatible-copy'}).bytes.length);
    for(const ref of ['A5','D2'])add(s,ref);
    const first=read(s,'compatibility',{limit:1});
    const second=read(s,'compatibility',{limit:1,offset:first.nextOffset});
    assert.deepEqual([first.items[0].cell,second.items[0].cell].sort(),['A5','D2']);
    assert.equal(second.truncated,false);
    assert.equal(inspect(s).threadLoss.authors,1);
    assert.equal(inspect(s).threadLoss.threads,2);
    s.undo();s.undo();
    assert.equal(inspect(s).blocked,0);
  }finally{s.close()}
});

const seed=input(cases[1][0]);
const comments='xl/threadedComments/threadedComment1.xml',people='xl/persons/person1.xml',manifest='[Content_Types].xml';
const link='xl/worksheets/_rels/sheet1.xml.rels';
const missing='{FFFFFFFF-FFFF-FFFF-FFFF-FFFFFFFFFFFF}';
function change(path,fn){
  const zip=unzipSync(seed);
  const xml=strFromU8(zip[path]),next=fn(xml,zip);
  assert.notEqual(next,xml);
  zip[path]=strToU8(next);
  return zipSync(zip);
}
for(const [scenario,part,mutate,message] of [
  ['wrong thread media type',manifest,x=>x.replace('ms-excel.threadedcomments','ms-excel.unknown'),/content type/],
  ['wrong person media type',manifest,x=>x.replace('ms-excel.person','ms-excel.unknown'),/content type/],
  ['external thread',link,x=>x.replace('Target="../threadedComments/threadedComment1.xml"','TargetMode="External" Target="https://example.invalid/thread"'),/relationship|external/i],
  ['shared part',link.replace('sheet1','sheet2'),(x,z)=>x.replace('</Relationships>',strFromU8(z[link]).match(/<Relationship Id="rIdThreadedComment1".*?\/>/)[0]+'</Relationships>'),/shared/],
  ['unregistered author',comments,x=>x.replace(/personId="[^"]+"/,'personId="'+missing+'"'),/person does not exist/],
  ['unregistered mention',comments,x=>x.replace('</text>','</text><mentions><mention mentionpersonId="'+missing+'" mentionId="'+missing+'" startIndex="0" length="3"/></mentions>'),/mention person/],
  ['empty thread part',comments,x=>x.replace(/<threadedComment .+<\/threadedComment>/,''),/empty/],
  ['repeated person',people,x=>x.replace('</personList>',x.match(/<person [^>]+\/>/)[0]+'</personList>'),/Duplicate XLSX person/],
  ['repeated comment',comments,x=>x.replace('</ThreadedComments>',x.match(/<threadedComment .+?<\/threadedComment>/)[0]+'</ThreadedComments>'),/Duplicate XLSX threaded/],
  ['missing parent',comments,x=>x.replace(/parentId="[^"]+"/,'parentId="'+missing+'"'),/parent does not exist/],
  ['circular parent',comments,x=>x.replace('<threadedComment ', '<threadedComment parentId="'+x.match(/ parentId="([^"]+)"/)[1]+'" '),/parent cycle/],
  ['invalid status',comments,x=>x.replace('<threadedComment ','<threadedComment done="2" '),/done/],
])test('Reject '+scenario,()=>{
  const bytes=change(part,mutate);
  assert.throws(()=>parseXlsxWorksheetModel(new Map(Object.entries(unzipSync(bytes))),id),message);
  const s=open('invalid.xlsx',bytes);
  try{
    assert.equal(ws(s).opaqueSource,true);
    assert.equal(inspect(s).incomplete,true);
    assert.throws(()=>read(s,'objects'));
    assert.throws(()=>s.compile({target:'compatible-copy'}),{code:'XLSX_UNSAFE_COMPATIBLE_COPY'});
  }finally{s.close()}
});
test('The matching legacy placeholder sets the visible reference, not a second note',()=>{
  const s=open('ref.xlsx',change(comments,x=>x.replace('ref="B8"','ref="B9"')),{preview:true});
  try{
    assert.equal(ws(s).threadedComments[0].reference,'B9');
    assert.equal(ws(s).reviewConversations[0].reference,'B8');
    assert.deepEqual(read(s,'objects').items.filter(r=>r.kind==='note').map(n=>n.reference),['B4']);
    assert.deepEqual(review(s).classicComments.map(n=>n.ref),['B4']);
    assert.deepEqual(inspect(s).examples,['Inventory!B8']);
  }finally{s.close()}
});

test('Missing conversation leaves readable fallback text, never a writable note or an invented reply',()=>{
  const zip=unzipSync(seed);
  const files=[comments,people];
  for(const f of files)delete zip[f];
  for(const f of [link,'xl/_rels/workbook.xml.rels',manifest]){
    zip[f]=strToU8(strFromU8(zip[f]).replace(/<(?:Override|Relationship) [^>]+\/>/g,
      tag=>/(?:persons|threadedComments)\//.test(tag)?'':tag));
  }
  const s=open('missing.xlsx',zipSync(zip),{preview:true});
  try{
    const fallback=read(s,'objects').items.find(r=>r.kind==='threadFallback');
    assert.equal(fallback.reference,'B8');
    assert.equal(fallback.readOnly,true);
    assert.equal(read(s,'object',{query:fallback.id}).readOnly,true);
    const note=review(s).classicComments.find(c=>c.ref==='B8');
    assert.equal(note.threadFallback,true);
    assert.equal(note.readOnly,true);
    assert.equal(note.text,fallback.text);
    assert.equal(note.author,'');
    const before=s.state();
    assert.throws(()=>add(s,'B8'),/legacy note/i);
    assert.throws(()=>s.apply({kind:'sheet.deleteComment',sheetId:id,cell:'B8'}),/threaded comment action/);
    assert.deepEqual(s.state(),before);
    assert.equal(ws(s).reviewConversations.length,0);
  }finally{s.close()}
});

test('U-H07/U-H08 persist and undo workbook-wide note and thread boxes without modifying any messages',()=>{
  const s=open('display.xlsx',seed,{preview:true});
  const boxes=book=>book.ast().preview.workbook.sheets.flatMap(({id,review})=>[
    ...review.classicComments,...review.conversations.map(c=>c.noteLayout)].map(note=>({
      sheetId:id,cell:note.ref,noteId:note.id,visible:note.visible,
    })));
  const all=visible=>s.apply({kind:'document.batch',commands:boxes(s).filter(n=>n.visible!==visible)
    .map(n=>({kind:'sheet.setCommentLayout',...n,visible}))});
  const flags=book=>boxes(book).map(n=>n.visible);
  const init=snapshot(s);
  try{
    assert.deepEqual(flags(s),[false,false,false]);
    const [note]=boxes(s);
    s.apply({kind:'sheet.setCommentLayout',...note,visible:true});
    assert.deepEqual(flags(s),[true,false,false]);
    for(const visible of [true,false]){
      all(visible);
      assert.deepEqual(flags(s),[visible,visible,visible]);
      s.undo();
      assert.deepEqual(flags(s),visible?[true,false,false]:[true,true,true]);
      s.redo();
      const frozen=s.state();
      const commands=boxes(s).map(n=>({kind:'sheet.setCommentLayout',...n,visible:!visible}));
      commands.at(-1).noteId='stale';
      assert.throws(()=>s.apply({kind:'document.batch',commands}),/not found/);
      assert.deepEqual(s.state(),frozen);
      assert.deepEqual(flags(s),[visible,visible,visible]);
      for(const mode of ['incremental','full']){
        const {bytes}=s.compile({mode});
        const r=open('reload.xlsx',bytes,{preview:true});
        try{
          assert.deepEqual(flags(r),[visible,visible,visible]);
          assert.deepEqual(snapshot(r),init);
          const saved=unzipSync(bytes),original=unzipSync(seed);
          for(const f of [people,comments,'xl/comments/comment1.xml','xl/comments/comment2.xml']){
            assert.ok(original[f]);
            assert.deepEqual(saved[f],original[f]);
          }
        }finally{r.close()}
      }
    }
  }finally{s.close()}
});
