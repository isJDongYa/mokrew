import assert from 'node:assert/strict';
import {mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {test} from 'node:test';
import {zipSync,unzipSync,strToU8,strFromU8} from 'fflate';
import {createXlsxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';
import {RunningTree} from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';

// The originals are private, read-only handoffs from a External instance.
// See C-107 for their provenance and the exact input hashes.
const folder=process.argv[2]??process.env.MOKREW_EXTERNAL_CAMERA_FIXTURES;
assert.ok(folder,'Supply the folder with came.xlsx, mcamera.xlsx and camnative3.xlsx');
const input=name=>readFileSync(join(folder,name+'.xlsx'));
const first='workbook:sheet:1',second='workbook:sheet:2',name='camera.xlsx';
const drawing='xl/drawings/drawing1.xml',vml='xl/drawings/vmlDrawing1.vml',media='xl/media/image1.png';
const dr='xl/drawings/_rels/drawing1.xml.rels',vr='xl/drawings/_rels/vmlDrawing1.vml.rels';
const sheet='xl/worksheets/sheet1.xml',sheetLinks='xl/worksheets/_rels/sheet1.xml.rels';
const seal='xl/drawings/drawing2.xml';
const text=(parts,path)=>strFromU8(parts[path]??new Uint8Array());
const books=['came','camnative3'].map(input);
const ast=(book,selector)=>book.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const objects=(book,sheetId=first)=>ast(book,{scope:'objects',sheetId}).items.filter(item=>item.kind==='drawing');
const cameraId=book=>objects(book).find(obj=>obj.drawingKind==='camera').id;
const object=(book,params={})=>ast(book,{scope:'object',sheetId:first,query:cameraId(book),...params});
const frame=book=>book.readWorkbookView({view:'camera',sheet:first,drawingId:cameraId(book)});
const display=(book,ref)=>String(frame(book).cells.flatMap(row=>row.cells).find(c=>c.ref===ref).value);
const raw=(book,ref)=>object(book).items.find(c=>c.reference===ref)?.value;
const edit=(sheet,cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
const move=book=>({kind:'sheet.setDrawingAnchor',sheetId:first,drawingId:cameraId(book),
  anchor:{kind:'oneCell',from:{row:10,column:8},width:128,height:72}});
const remove=book=>({kind:'sheet.deleteDrawing',sheetId:first,drawingId:cameraId(book)});
const insert=sheetId=>({kind:'sheet.insertRows',sheetId,beforeRow:2,count:2});
const rename={kind:'workbook.renameSheet',sheetId:second,name:"Dock's East"};
const preserve=(a,b,parts,mode)=>{
  for(const key of parts){
    assert.ok(a[key],key);
    if(mode==='full'&&(key.endsWith('.rels')||key===seal)){
      assert.equal(text(a,key).replace(/\r\n/gu,'\n'),text(b,key).replace(/\r\n/gu,'\n'),key);
    }else assert.deepEqual(a[key],b[key],key);
  }
};
function checkModes(book,check){
  for(const mode of ['incremental','full']){
    const bytes=book.compile({mode}).bytes;
    const next=open(name,bytes,{preview:false});
    try{
      assert.deepEqual(next.ast().parseDiagnostics,[]);
      check(next,unzipSync(bytes),mode);
    }finally{next.close()}
  }
}
function checkPair(book,parts,source){
  assert.equal(object(book).camera.source,source);
  const xml=text(parts,drawing),legacy=text(parts,vml);
  assert.match(xml,/<mc:AlternateContent\b.*?<mc:Choice\b[^>]+Requires="a14".*?<mc:Fallback\s*\/>.*?<\/mc:AlternateContent>/su);
  assert.ok(xml.includes('cellRange="='+source+'"'),xml);
  assert.ok(legacy.includes('<x:FmlaPict>'+source+'</x:FmlaPict>'),legacy);
  assert.ok(legacy.includes('="'+object(book).camera.legacyShapeId+'"'));
}
function variant(changes){
  const parts=unzipSync(books[0]);
  for(const [path,change] of changes){
    const prior=text(parts,path),value=change(prior);
    assert.notEqual(value,prior,path);parts[path]=strToU8(value);
  }
  return Buffer.from(zipSync(parts));
}
test('C-107 source handoff from Mokrew to External changes the linked readings, without changing the range',()=>{
  const file=open(name,input('mcamera'),{preview:false});
  try{
    assert.equal(object(file).camera.source,"'Intake readings'!$B$2:$D$5");
    assert.equal(object(file).camera.legacyShapeId,'0');
    assert.equal(raw(file,'C3'),11);assert.equal(raw(file,'C4'),22);
  }finally{file.close()}
});
for(const [index,source] of books.entries()){
  const location=index?"'Intake readings'!$B$2:$D$5":'$C$4:$C$7';
  const original=unzipSync(source);
  const sourceSheet=index?second:first;
  const id=index?'_x0000_s1025':'_x0000_s2049';
  const ref=index?'C4':'C5',before=index?26:77,after=index?30:88;
  const label=index?'External re-save of Mokrew picture':'External local camera';
  test('C-107 '+label+' shows live native values to Agent and picture and preserves source bytes',()=>{
    for(const preview of [true,false]){
      const s=open(name,source,{preview});
      try{
        assert.deepEqual(s.ast().parseDiagnostics,[]);
        const state=s.state(),astBefore=s.ast(),audit=s.auditTrail();
        assert.equal(object(s).sourceSheetId,sourceSheet);assert.equal(object(s).camera.legacyShapeId,id);
        assert.equal(raw(s,ref),before);assert.equal(display(s,ref),index?'26.0':'77');
        const all=object(s).items,firstPage=object(s,{limit:2});
        assert.deepEqual(firstPage.items,all.slice(0,2));
        assert.deepEqual(object(s,{offset:firstPage.nextOffset}).items,all.slice(2));
        assert.equal(s.ast(),astBefore);assert.deepEqual(s.state(),state);assert.deepEqual(s.auditTrail(),audit);
        assert.deepEqual(s.serialize(),source);
        s.apply(index?edit(second,'C3',15):edit(first,'C5',88));
        const verify=book=>{
          assert.equal(raw(book,ref),after);
          assert.equal(display(book,ref),index?'30.0':'88');
          assert.equal(object(book).camera.source,location);
          assert.equal(objects(book,second)[0].name,'Inspection seal');
        };
        verify(s);assert.ok(s.undo());assert.equal(raw(s,ref),before);
        assert.equal(display(s,ref),index?'26.0':'77');assert.ok(s.redo());
        checkModes(s,(book,parts,mode)=>{
          verify(book);checkPair(book,parts,location);
          preserve(original,parts,[drawing,vml,dr,vr,media,seal],mode);
        });
      }finally{s.close()}
    }
  });
  test('C-107 '+label+' moves the DrawingML and VML anchors, updates references on insert and retains the MCE wrapper',()=>{
    const s=open(name,source);
    try{
      const originalAnchor=object(s).anchor;
      s.apply(move(s));
      assert.equal(object(s).anchor.from.row,10);assert.equal(object(s).anchor.from.column,8);
      checkModes(s,(book,parts,mode)=>{
        checkPair(book,parts,location);
        assert.match(text(parts,vml),/<x:Anchor>7,0,9,0,/u);
        assert.match(text(parts,vml),/width:96pt;/u);assert.match(text(parts,vml),/height:54pt;/u);
        assert.match(text(parts,drawing),/<a:ext cx="1219200" cy="685800"/u);
        preserve(original,parts,[dr,vr,media,seal],mode);
      });
      assert.ok(s.undo());assert.deepEqual(object(s).anchor,originalAnchor);
      if(index)s.apply(rename);
      s.apply(insert(sourceSheet));
      const shifted=index?"'Dock''s East'!$B$4:$D$7":'$C$6:$C$9';
      checkModes(s,(book,parts,mode)=>{
        checkPair(book,parts,shifted);
        assert.equal(raw(book,index?'C6':'C7'),before);
        assert.equal(object(book).anchor.from.row,originalAnchor.from.row+(index?0:2));
        if(!index)assert.match(text(parts,vml),/<x:Anchor>5,1,5,26,6,4,10,3<\/x:Anchor>/u);
        const sealObject=objects(book,second)[0];
        assert.equal(sealObject.name,'Inspection seal');
        assert.equal(sealObject.anchor.from.row,index?5:3);
        preserve(original,parts,[dr,vr,media,...(index?[]:[seal])],mode);
      });
      if(index){
        s.apply({kind:'workbook.deleteSheet',sheetId:second});
        checkModes(s,(book,parts)=>{
          checkPair(book,parts,'#REF!');assert.equal(object(book).camera.broken,true);
          assert.throws(()=>frame(book),/workbook/u);
        });
      }
    }finally{s.close()}
  });
  test('C-107 '+label+' deletes its two branches and unshared package edges only, with undo and redo',()=>{
    const s=open(name,source);
    try{
      s.apply(remove(s));assert.deepEqual(objects(s),[]);
      assert.ok(s.undo());assert.equal(raw(s,ref),before);assert.ok(s.redo());
      checkModes(s,(book,parts)=>{
        assert.deepEqual(objects(book),[]);
        assert.equal(objects(book,second)[0].name,'Inspection seal');
        preserve(original,parts,[seal]);
        for(const key of [drawing,dr,vml,vr,media])assert.ok(!parts[key],key);
        assert.doesNotMatch(text(parts,sheet),/<(?:legacyDrawing|drawing)\b/u);
        assert.doesNotMatch(text(parts,sheetLinks),/vmlDrawing|drawing1\.xml/u);
        assert.doesNotMatch(text(parts,'[Content_Types].xml'),/drawing1\.xml|vmlDrawing1\.vml/u);
      });
    }finally{s.close()}
  });
}
test('C-107 shared drawing and VML image relationships survive deletion on the same sheet',()=>{
  const image=[drawing,xml=>{
    const sibling=xml.match(/<xdr:twoCellAnchor.*?<\/xdr:twoCellAnchor>/su)[0].replace('id="2"','id="7"')
      .replace(/<a:extLst>.*?<\/a:extLst>/su,'').replace('图片 1','Plain');
    return xml.replace('</xdr:wsDr>',sibling+'</xdr:wsDr>');
  }];
  const shape=[vml,xml=>xml.replace('</xml>','<v:shape id="_x0000_s2099" type="#_x0000_t75"><v:imagedata o:relid="rId1"/><x:ClientData ObjectType="Pict"/></v:shape></xml>')];
  for(const changes of [[image,shape],[image],[shape]]){
    const bytes=variant(changes),s=open(name,bytes),original=unzipSync(bytes);
    try{
      s.apply(remove(s));
      checkModes(s,(book,parts,mode)=>{
        const keep=[media,seal];
        if(changes.includes(image)){
          assert.equal(objects(book).length,1);assert.equal(objects(book)[0].drawingKind,'image');
          assert.doesNotMatch(text(parts,drawing),/cameraTool|AlternateContent/u);
          keep.push(dr);
        }else{assert.ok(!parts[dr]);assert.ok(!parts[drawing])}
        if(changes.includes(shape)){
          assert.match(text(parts,vml),/_x0000_s2099/);assert.doesNotMatch(text(parts,vml),/_x0000_s2049/);
          keep.push(vr);
        }else{assert.ok(!parts[vr]);assert.ok(!parts[vml])}
        preserve(original,parts,keep,mode);
      });
    }finally{s.close()}
  }
});
test('C-107 conflicting MCE branch, legacy source, shape or image ownership rejects structural writes without committing',()=>{
  for(const change of [
    [drawing,xml=>xml.replace('<mc:Fallback/>','<mc:Fallback><xdr:sp/></mc:Fallback>')],
    [vml,xml=>xml.replace('$C$4:$C$7','$D$4:$D$7')],
    [vml,xml=>xml.replace('_x0000_s2049','_x0000_s2099')],
    [vml,xml=>xml.replace('</xml>','<v:shape id="_x0000_s2049"/></xml>')],
    [vr,xml=>xml.replace('../media/image1.png','../media/missing.png')],
  ]){
    const bytes=variant([change]),book=open(name,bytes);
    try{
      const state=book.state(),snapshot=book.ast();
      if(snapshot.parseDiagnostics.length){
        assert.match(snapshot.parseDiagnostics[0].message,/Duplicate XLSX VML shape id/u);
        assert.throws(()=>objects(book),/无法解析/u);
        assert.deepEqual(book.serialize(),bytes);continue;
      }
      for(const command of [move(book),remove(book),insert(first)]){
        assert.throws(()=>book.apply(command),/照相机/u);
        assert.deepEqual(book.state(),state);assert.equal(book.ast(),snapshot);
        assert.deepEqual(book.serialize(),bytes);
      }
    }finally{book.close()}
  }
});

test('C-107 document_read follows the same External camera via AST before editing, before save and on disk',async()=>{
  const temp=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-linked-camera-')));
  const old=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  let runtime;
  try{
    process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(temp,'Home');
    const project=join(temp,'Project'),path=join(project,name);
    mkdirSync(project);writeFileSync(path,books[1]);
    runtime=new RunningTree(join(temp,'runtime'));
    const {id:workspace}=await runtime.dispatch('workspace.add',{name:'Cameras',path:project});
    const openFile=()=>runtime.dispatch('document.open',{workspace,path});
    let {id}=await openFile();
    const tool=async(name,input)=>{
      let result=await runtime.dispatch('tool.invoke',{workspace,name,input:{id,...input}});
      if(result.detailResource)result=JSON.parse(runtime.resources.bytes(result.detailResource).toString());
      assert.ok(result.ok,result.text);return JSON.parse(result.text);
    };
    const list=await tool('document_read',{xlsx:{sheetId:first,scope:'objects'}});
    const query=list.content.xlsx.items.find(item=>item.drawingKind==='camera').id;
    const check=async value=>{
      const read=await tool('document_read',{xlsx:{sheetId:first,scope:'object',query}});
      assert.equal(read.content.kind,'xlsx.ast-selection');
      const obj=read.content.xlsx;
      assert.equal(obj.sourceSheetId,second);
      assert.equal(obj.items.find(cell=>cell.reference==='C3').value,value);
      const formula=obj.items.find(cell=>cell.reference==='C4');
      assert.equal(formula.value,value*2);assert.equal(formula.formattedValue,(2*value).toFixed(1));
      return read.document;
    };
    const before=await check(13);
    assert.equal(before.revision,list.document.revision);assert.deepEqual(readFileSync(path),books[1]);
    await tool('document_edit',{revision:before.revision,command:edit(second,'C3',15)});
    assert.ok((await check(15)).revision>before.revision);
    assert.deepEqual(readFileSync(path),books[1]);
    await tool('document_save',{});
    await runtime.dispatch('document.discard',{id});
    ({id}=await openFile());await check(15);
  }finally{
    if(runtime)await runtime.close();
    if(old===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=old;
    rmSync(temp,{recursive:true,force:true,maxRetries:3});
  }
});
