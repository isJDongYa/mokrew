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
import { createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';
// File-level obligations in P1 §§18.3, 18.4, 18.7, 18.8 and 18.11.
// Synthetic inputs below are derived only in memory. Native revisions are
// appended by the editor, never by the fixture manipulation helpers.
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {resolve} from 'node:path';
import {fileURLToPath} from 'node:url';
import {strToU8 as data,strFromU8 as text,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('revision-text-styles', { iso: true });
const {fixtures:fx,reportFile:output}=runFiles;
const ecma=runFiles.schema,iso=runFiles.iso;
const {parseXlsxStylesModel,resolveXlsxTableStyle}=await xlsxPart('spreadsheet/styles.js');
const {validateOoxmlSchema}=await installed('document/dist/opc/ooxml/schemaValidation.js');
const {parseOoxmlXml}=await installed('document/dist/opc/ooxml/xmlAst.js');
const hash=b=>createHash('sha256').update(b).digest('hex');
const pack=z=>Buffer.from(zipSync(z,{level:1}));
const read=z=>open('sample.xlsx',z instanceof Uint8Array?z:pack(z),{preview:false});
const modes=['incremental','full'];
const header='xl/revisions/header.xml',a='xl/revisions/operations-a.xml',b='xl/revisions/operations-b.xml',users='xl/revisions/users.xml';
const revisionParts=[header,users,a,b],page='xl/worksheets/sheet1.xml',strings='xl/sharedStrings.xml',styles='xl/styles.xml';
const sheetId='workbook:sheet:1',sheet42='workbook:sheet:42';
const ws=s=>s.ast().worksheets.get(sheetId),history=s=>s.ast().workbook.revisionHistory;
const files=['55-shared-workbook-revision-history','113-compound-revisions','41-multilingual-label-formulas',
  '48-coating-register-styles','104-worksheet-copy-source','62-soundings-standard-parts',
  '90-strict-calendar-lexicals','90-transitional-calendar-lexicals'];
const stats={originals:{},profiles:{}};
const originals=Object.fromEntries(files.map(key=>{
  const name='xlsx-'+key+'.xlsx',input=readFileSync(resolve(fx,name));
  const short=key.startsWith('90-')?'90-'+key.split('-')[1]:key.split('-')[0];
  stats.originals[short]={name,sha256:hash(input)};
  return [short,unzipSync(input)];
}));
const main='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const rel='http://schemas.openxmlformats.org/officeDocument/2006/';
const draw='http://schemas.openxmlformats.org/drawingml/2006/';
function family(z,strict){
  if(!strict)return z;
  return Object.fromEntries(Object.entries(z).map(([p,bytes])=>[p,!/\.(?:xml|rels)$/u.test(p)?bytes:
    data(text(bytes).replaceAll(main,'http://purl.oclc.org/ooxml/spreadsheetml/main')
      .replaceAll(rel,'http://purl.oclc.org/ooxml/officeDocument/')
      .replaceAll(draw,'http://purl.oclc.org/ooxml/drawingml/'))]));
}
function edit(z,p,from,to){
  const xml=text(z[p]),next=xml.replace(from,to);
  assert.notEqual(next,xml,p+' '+String(from));
  return {...z,[p]:data(next)};
}
function normalized(bytes,path){
  const tag=n=>[n.name.namespaceUri,n.name.localName];
  const walk=n=>n.kind==='element'?[tag(n),n.attributes.map(a=>[tag(a),a.value]).sort(),n.children.map(walk)]:n.value;
  return walk(parseOoxmlXml(text(bytes),path).children.find(n=>n.kind==='element'));
}
function native(profile,path,xml,valid=true){
  const check=validateOoxmlSchema(new Map([[path,data(xml)]]),[{path,contentType:'application/xml'}],profile);
  assert.equal(check.checkedParts,1,path);
  assert.equal(check.invalidParts,valid?0:1,path+' '+JSON.stringify(check.issues));
  if(!valid)assert.equal(check.issues[0].part,path);
}
const variants=[];
for(const profile of ['strict','transitional']){
  const strict=profile==='strict';
  const record=stats.profiles[profile]={rounds:[],issues:[],enums:[]};
  const samples=[];
  const capture=(z,path,label='sample')=>{
    const xml=text(z[path]);
    native(profile,path,xml);
    samples.push([label,path,xml]);
  };
  variants.push({profile,samples,record});
  function round(label,z,parts,verify,change){
    const doc=read(z);
    try{
      assert.equal(doc.ast().workbook.conformance,profile);
      for(const p of parts)capture(z,p,'walk');
      for(const phase of ['source','edited']){
        const more=phase==='edited'?change(doc)??[]:[];
        verify(doc,phase);
        for(const mode of modes){
          const bytes=doc.compile({mode}).bytes,archive=unzipSync(bytes),again=read(bytes);
          try{
            verify(again,phase);
            const signatures={};
            if(label==='104')assert.deepEqual(archive['xl/drawings/vmlDrawing1.vml'],z['xl/drawings/vmlDrawing1.vml']);
            for(const p of [...parts,...more]){
              capture(archive,p,label+'-'+phase+'-'+mode);
              signatures[p]=hash(archive[p]);
              if(phase==='source')assert.deepEqual(normalized(archive[p],p),normalized(z[p],p));
            }
            record.rounds.push({label,phase,mode,signatures});
          }finally{again.close()}
        }
      }
    }finally{doc.close()}
  }
  function reject(z,p,from,to,expected){
    const changed=edit(z,p,from,to);
    let messages=[];
    try{
      const doc=read(changed);
      try{
        messages=[...doc.ast().parseDiagnostics.map(d=>d.message),...(history(doc)?.issues??[])
          .filter(i=>i.path===p).map(i=>i.reason)];
      }finally{doc.close()}
    }catch(error){messages=[error.message]}
    const reason=messages.find(m=>expected.test(m));
    assert.ok(reason,[p,from,expected,...messages].join(' '));
    record.issues.push({path:p,from:String(from),to,reason});
  }
  function combination(z,p,kind,parameters,verify){
    const doc=read(z);
    try{
      verify(doc);
      const sheet=doc.ast().workbook.sheets[0].id;
      doc.apply({kind:'sheet.setCell',sheet,cell:'AZ99',value:79});
      for(const mode of modes){
        const bytes=doc.compile({mode}).bytes,again=read(bytes);
        try{
          verify(again);
          for(const part of p)capture(unzipSync(bytes),part,kind+'-'+mode);
        }finally{again.close()}
      }
      record.enums.push({kind,parameters});
    }finally{doc.close()}
  }

  const source=family(originals['55'],strict);
  const compound=family(originals['113'],strict);
  test(profile+' / 55 original twelve record kinds and 113 append-only tracked transactions',()=>{
    round('55',source,revisionParts,(s,phase)=>{
      const h=history(s);
      assert.deepEqual(h.issues,[]);
      assert.deepEqual(h.batches[0].sheetIds,[7,42,12]);
      assert.deepEqual(h.batches[0].reviewedIds,[1]);
      assert.deepEqual(h.users.map(u=>u.id),[11,12]);
      assert.equal(new Set(h.batches.flatMap(v=>v.records.map(r=>r.kind))).size,12);
      const named=h.batches[1].records.find(r=>r.kind==='rdn');
      assert.deepEqual(named.definition,{oldFormula:'Revenue!$B$3',formula:'Revenue!$B$4'});
      assert.equal(h.batches[0].records[1].after.inlineText.runs.length,2);
      assert.equal(h.batches[0].records[4].undo[0].dr,'D1:D30');
      assert.equal(h.batches[1].records[0].before.formula,'B4*2');
      assert.equal(h.batches[1].records[0].after.formula,'B4*3');
      if(phase==='edited')assert.equal(h.batches[0].records[0].after.value,'142');
    },s=>{s.apply({kind:'sheet.setTypedCell',sheetId:sheet42,cell:'B4',content:{kind:'number',value:183}})});
    const revisionIdentity={guid:'{DBB80538-E13D-421C-A8F8-BE05A8392031}',author:'Test',dateTime:'2026-12-16T03:00:00Z'};
    round('113',compound,revisionParts,(s,phase)=>{
      const h=history(s);
      assert.deepEqual(h.issues,[]);
      assert.equal(h.batches.length,phase==='source'?2:3);
      if(phase==='edited'){
        const created=h.batches[2];
        assert.equal(created.id,revisionIdentity.guid);
        assert.deepEqual(created.records.map(r=>[r.reference,r.revisionId,r.after.value]),[['F4',13,'Checked'],['F5',14,'Checked']]);
      }
    },s=>{
      const commands=['F4','F5'].map(cell=>({kind:'sheet.setTypedCell',sheetId:sheet42,cell,
        content:{kind:'inlineString',value:{kind:'plain',text:'Checked'}}}));
      const snapshot=history(s);
      s.apply({kind:'document.batch',commands,revisionIdentity});
      assert.ok(s.undo());assert.deepEqual(history(s),snapshot);assert.ok(s.redo());
      return [history(s).batches.at(-1).logPart];
    });
  });

  const dxf='<numFmt numFmtId="165" formatCode="0.000"/><alignment horizontal="center" textRotation="90"/>';
  let changed=edit(source,a,'<rcc rId="1" sId="42">','<rcc rId="1" sId="42" odxf="1" dxf="1" ua="true" ra="0">');
  changed=edit(changed,a,'<nc r="B4">','<nc r="B4" s="0" cm="0" vm="0" ph="1">');
  changed=edit(changed,a,'<v>142</v></nc>','<v>142</v></nc><odxf>'+dxf+'</odxf><ndxf><font><i/></font></ndxf>');
  changed=edit(changed,a,'<r><t>Critical ','<r><rPr><rFont val="Test"/><charset val="128"/><b/></rPr><t>Critical ');
  changed=edit(changed,a,'</rrc>','<rfmt sheetId="7" sqref="C9"><dxf>'+dxf+'</dxf></rfmt></rrc>');
  changed=edit(changed,b,'destination="G8:G9"/>','destination="G8:G9"><undo index="1" exp="area" cs="1" dr="$B$8" dn="Area"/>'+
    '<rfmt sheetId="7" sqref="G8:G9"/><rcc rId="9" sId="7"><nc r="G8"><v>25</v></nc></rcc></rm>');
  changed=edit(changed,b,'<ris rId="9"','<ris rId="10"');
  changed=edit(changed,b,'autoFormatId="5"','autoFormatId="5" applyNumberFormats="1" applyWidthHeightFormats="0"');
  const expression=['ref','refError','area','areaError','computedArea'];
  const actions=['insertRow','insertCol','deleteRow','deleteCol'];
  test(profile+' / mixed nested revisions, dxf fragments, undo expression kinds and revision actions',()=>{
    for(const [i,exp] of expression.entries()){
      const action=actions[i%4],act=i%2?'delete':'add';
      let z=edit(changed,b,'exp="area" cs="1"','exp="'+exp+'" cs="true"');
      const deleted=['A1','$A$1','A$1','$A1','XFD1048576'][i];
      z=edit(z,b,'dr="$B$8"','dr="'+deleted+'"');
      if(action.startsWith('insert'))z=edit(z,a,/<undo[^>]+\/>/u,'');
      if(action!=='deleteCol')z=edit(z,a,'action="deleteCol"','action="'+action+'"');
      if(act!=='add')z=edit(z,b,/action="add"/gu,'action="'+act+'"');
      if(i===0)for(const part of [a,b])capture(z,part,'walk');
      combination(z,[a,b],'revision',{exp,action,act,deleted},doc=>{
        const h=history(doc);
        assert.deepEqual(h.issues,[]);
        const [r,c,,,row]=h.batches[0].records;
        const {styleIndex,cellMetadataIndex,valueMetadataIndex,phonetic}=r.after;
        assert.deepEqual([styleIndex,cellMetadataIndex,valueMetadataIndex,phonetic],[0,0,0,true]);
        assert.equal(r.beforeFormat.numberFormat.code,'0.000');
        assert.equal(r.beforeFormat.alignment.textRotation,90);
        assert.ok(Object.isFrozen(r.beforeFormat.alignment));
        assert.equal(r.afterFormat.font.italic,true);
        assert.equal(c.after.inlineText.runs[0].properties.charset,128);
        assert.equal(row.attributes.action,action);
        assert.equal(row.changes[1].afterFormat.numberFormat.id,165);
        const records=h.batches[1].records;
        assert.equal(records[2].undo[0].exp,exp);
        assert.equal(records[2].undo[0].dr,deleted);
        assert.equal(records[2].changes[1].after.value,'25');
        assert.deepEqual(records.filter(r=>['rcmt','rcv'].includes(r.kind)).map(r=>r.attributes.action),[act,act]);
        assert.equal(records.at(-1).attributes.applyNumberFormats,'1');
      });
    }
  });
  test(profile+' / revision errors stay attached to the originating part',()=>{
    reject(source,a,'action="deleteCol"','action="insertRow"',/invalidUndo/u);
    reject(source,a,'exp="ref"','exp="invalid"',/invalidUndo/u);
    reject(source,a,'exp="ref"','exp="ref" array="on"',/invalidUndo/u);
    reject(source,a,'dr="D1:D30"','dr="bad"',/invalidUndo/u);
    reject(source,a,'dr="D1:D30"','dr="XFE1"',/invalidUndo/u);
    reject(source,a,'<nc r="B4">','<nc r="B4" s="-1">',/invalidRevisionCell/u);
    reject(source,a,'<oc r="B4">','<oc r="B4" t="inlineStr">',/invalidRevisionCell/u);
    reject(source,a,'<nc r="B4"','<oc r="C9"/><nc r="B4"',/invalidRevisionChildren/u);
    reject(source,a,'length="4"','length="-1"',/invalidRevisionNumber/u);
    reject(changed,a,'textRotation="90"','textRotation="181"',/invalidRevisionFormat/u);
    reject(changed,a,'dxf="1"','dxf="bad"',/invalidRevisionFlag/u);
    reject(source,b,'autoFormatId="5"','autoFormatId="-1"',/invalidRevisionNumber/u);
    reject(source,b,'name="SalesTarget"','name="SalesTarget" shortcutKey="256"',/invalidRevisionNumber/u);
    reject(source,b,'action="add"','action="move"',/invalidRevisionAction/u);
    reject(source,b,'</rdn>','<formula>2</formula></rdn>',/invalidRevisionChildren/u);
    reject(source,b,'newLength="13"','newLength="-1"',/invalidRevisionNumber/u);
    reject(source,b,'fieldId="3"','fieldId="invalid"',/invalidRevisionRecord/u);
    reject(source,users,'id="11"','id="12"',/duplicateUserId/u);
    reject(source,users,'dateTime="2026-02-04T11:15:00Z"/>','dateTime="2026-02-04T11:15:00Z"><extLst/><extLst/></userInfo>',/invalidUserChildren/u);
    reject(source,header,'</header>','<reviewedList><reviewed rId="1"/></reviewedList></header>',/invalidHeaderChildren/u);
  });

  const seed=family(originals['41'],strict);
  const note=(author,body)=>({kind:'sheet.setComment',sheetId,cell:'L6',author,text:body});
  const originalText={kind:'plain',text:'Sample'};
  const draft=read(seed);
  draft.apply(note('Review',originalText));
  const comments=ws(draft).commentsPartPath;
  let rich=unzipSync(draft.compile({mode:'incremental'}).bytes);
  draft.close();
  const xdr=strict?'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing':draw+'spreadsheetDrawing';
  function marker(name,col,row){
    return '<xdr:'+name+'><xdr:col>'+col+'</xdr:col><xdr:colOff>1200</xdr:colOff><xdr:row>'+row+
      '</xdr:row><xdr:rowOff>3500</xdr:rowOff></xdr:'+name+'>';
  }
  const pr='<commentPr xmlns:xdr="'+xdr+'" altText="Review"><anchor moveWithCells="1">'+marker('from',11,5)+marker('to',15,9)+'</anchor></commentPr>';
  const runs='<r><rPr><rFont val="Marks"/><charset val="128"/><b/><family val="2"/><i val="0"/><b val="0"/></rPr><t>東</t></r>'+
    '<r><rPr><sz val="12"/><u/></rPr><t>京都</t></r>';
  const prefixed=runs.replace(/<(\/?)([a-z]+)/gu,'<$1x:$2');
  const ph='<rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="0"/>';
  rich=edit(rich,comments,'<t>Sample</t></text>',runs+ph+'</text>'+pr);
  rich=edit(rich,strings,'<x:t>東京都</x:t>',prefixed);
  rich=edit(rich,page,'<x:t>大阪府</x:t>',prefixed.replace('東','大').replace('京都','阪府'));
  const newString={kind:'rich',runs:[{text:'横',properties:{font:'Test',bold:true,family:2,charset:128}},{text:'浜'}],
    phoneticRuns:[{start:0,end:2,text:'ヨコハマ'}],phoneticProperties:{fontId:0,type:'noConversion',alignment:'distributed'}};
  const inline=s=>ws(s).cells.find(c=>c.reference==='H6').content.value;
  const label=s=>s.ast().sharedStrings.find(v=>v.text==='東京都');
  test(profile+' / native 41 string table, inline and comment text and shared properties',()=>{
    const original=read(seed);
    try{
      assert.equal(inline(original).phoneticRuns[0].text,'オオサカ');
      assert.equal(label(original).phoneticRuns[1].text,'ト');
      for(const part of [strings,page])capture(seed,part,'original');
    }finally{original.close()}
    round('41',rich,[strings,page,comments],(s,phase)=>{
      const item=ws(s).comments[0];
      assert.equal(item.properties.anchor.from.column,11);
      assert.equal(item.properties.altText,'Review');
      assert.equal(item.properties.textVAlign,'top');
      if(phase==='edited'){
        assert.equal(item.author.name,'Revised');
        for(const v of [s.ast().sharedStrings.find(v=>v.text==='横浜'),inline(s),item.text]){
          assert.equal(v.text,'横浜');
          assert.equal(v.runs[0].properties.bold,true);
          assert.equal(v.phoneticRuns[0].text,'ヨコハマ');
          assert.equal(v.phoneticProperties.type,'noConversion');
        }
      }else{
        for(const value of [label(s),inline(s),item.text]){
          assert.equal(value.runs[0].properties.font,'Marks');
          assert.equal(value.runs[0].properties.bold,false);
          assert.equal(value.runs[0].properties.charset,128);
          assert.equal(value.runs[0].properties.family,2);
          assert.equal(value.runs[1].properties.underline,'single');
          assert.equal(value.phoneticProperties.type,'fullwidthKatakana');
        }
      }
    },s=>{
      s.apply({kind:'sheet.setSharedString',sheetId,cell:'H5',item:newString});
      s.apply({kind:'sheet.setTypedCell',sheetId,cell:'H6',content:{kind:'inlineString',value:newString}});
      s.apply(note('Revised',newString));
    });
  });
  test(profile+' / comment alignments, phonetic enums, optional author collections and malformed text',()=>{
    const aligns=['left','center','right','justify','distributed'],valigns=['top','center','bottom','justify','distributed'];
    const types=['fullwidthKatakana','halfwidthKatakana','Hiragana','noConversion'],positions=['left','center','distributed','noControl'];
    for(const [i,x] of aligns.entries()){
      const y=valigns[i],type=types[i%4],alignment=positions[i%4];
      let z=edit(rich,comments,'altText="Review"','altText="Review" textHAlign="'+x+'" textVAlign="'+y+'"');
      z=edit(z,comments,'<phoneticPr ','<phoneticPr type="'+type+'" alignment="'+alignment+'" ');
      z=edit(z,page,'</x:sheetData>','</x:sheetData><x:phoneticPr type="'+type+'" alignment="'+alignment+'" fontId="0"/>');
      if(i===0)capture(z,page,'walk');
      combination(z,[comments,page],'comment',{x,y,type,alignment},s=>{
        const comment=ws(s).comments[0];
        assert.equal(comment.text.phoneticProperties.type,type);
        assert.equal(comment.text.phoneticProperties.alignment,alignment);
        assert.equal(comment.properties.textHAlign,x);
        assert.equal(comment.properties.textVAlign,y);
        assert.equal(ws(s).phoneticProperties.type,type);
      });
    }
    if(strict){
      const empty=edit(rich,comments,/<authors>.*<\/commentList>/su,'<authors/><commentList/>');
      const doc=read(empty);
      try{
        assert.equal(ws(doc).comments.length,0);
        doc.apply(note('Review',originalText));
        assert.equal(ws(doc).comments[0].authorId,0);
        capture(unzipSync(doc.compile({mode:'full'}).bytes),comments);
      }finally{doc.close()}
    }
    reject(rich,comments,'authorId="0"','authorId="8"',/authorId/iu);
    reject(rich,comments,'<authors>','<authors><unknown/>',/authors/iu);
    reject(rich,comments,'</authors>','<author>Review</author></authors>',/unique/iu);
    reject(rich,comments,'<commentList>','<commentList><unknown/>',/commentList/iu);
    reject(rich,comments,'altText="Review"','textVAlign="left"',/alignment/iu);
    reject(rich,comments,'altText="Review"','textHAlign="top"',/alignment/iu);
    reject(rich,comments,'eb="2"','eb="9"',/phonetic/iu);
    reject(rich,comments,'<phoneticPr ','<phoneticPr type="lower" ',/phonetic/iu);
    reject(rich,comments,'<phoneticPr ','<phoneticPr alignment="right" ',/phonetic/iu);
    reject(rich,page,'<x:family val="2"/>','<x:family val="bad"/>',/family/iu);
    reject(rich,page,'<x:charset val="128"/>','<x:charset val="256"/>',/charset/iu);
    reject(rich,page,'<x:t>阪府</x:t>','<x:t>阪府</x:t><x:t>2</x:t>',/rich text run/iu);
  });
  if(!strict)test('104 / retained VML, edited legacy comment and author table',()=>{
    const p='xl/comments/comment1.xml';
    round('104',originals['104'],[p],(s,phase)=>{
      const comment=ws(s).comments.find(c=>c.reference==='C4');
      assert.equal(comment.author.name,phase==='edited'?'Test':'Inspection desk');
      assert.equal(comment.text.text,phase==='edited'?'横浜':'Recheck gasket before approval');
    },s=>{s.apply({...note('Test',newString),cell:'C4'})});
  });

  let coating=family(originals['48'],strict);
  if(strict){
    // P4 physical border edges become logical LTR edges for this derived host.
    coating=edit(coating,styles,/<(\/?)x:left\b/gu,'<$1x:start');
    coating=edit(coating,styles,/<(\/?)x:right\b/gu,'<$1x:end');
  }
  const regions=('wholeTable headerRow totalRow firstColumn lastColumn firstRowStripe secondRowStripe firstColumnStripe secondColumnStripe '+
    'firstHeaderCell lastHeaderCell firstTotalCell lastTotalCell firstSubtotalColumn secondSubtotalColumn thirdSubtotalColumn '+
    'firstSubtotalRow secondSubtotalRow thirdSubtotalRow blankRow firstColumnSubheading secondColumnSubheading thirdColumnSubheading '+
    'firstRowSubheading secondRowSubheading thirdRowSubheading pageFieldLabels pageFieldValues').split(' ');
  const regionDefs=regions.map(type=>'<x:tableStyleElement type="'+type+'"'+
    (type==='firstRowStripe'?' size="2"':' dxfId="0"')+'/>').join('');
  let formatted=edit(coating,styles,'<x:fonts count=', '<x:numFmts count="1"><x:numFmt numFmtId="172" formatCode="0.000"/></x:numFmts><x:fonts count=');
  formatted=edit(formatted,styles,'<x:font><x:sz val="11" />','<x:font><x:charset val="128"/><x:sz val="11" />');
  formatted=edit(formatted,styles,'name="Coating approved" ','');
  formatted=edit(formatted,styles,'</x:font><x:fill><x:patternFill patternType="solid"><x:fgColor rgb="FFCCEAAE"',
    '</x:font><x:numFmt numFmtId="172" formatCode="0.000"/><x:fill><x:patternFill patternType="solid"><x:fgColor rgb="FFCCEAAE"');
  formatted=edit(formatted,styles,'</x:dxf>','<x:alignment horizontal="left" vertical="center" textRotation="255"/></x:dxf>');
  formatted=edit(formatted,styles,/count="3"><x:tableStyleElement .*?<\/x:tableStyle>/u,'count="28">'+regionDefs+'</x:tableStyle>');
  const styleModel=s=>s.ast().textResources.styles;
  test(profile+' / 48 number formats, direct and differential alignment, optional style name and dxfId',()=>{
    capture(coating,styles,'original');
    const original=read(coating);
    try{assert.equal(styleModel(original).namedStyles[1].name,'Coating approved')}finally{original.close()}
    round('48',formatted,[styles],(s,phase)=>{
      const parsed=styleModel(s),style=parsed.tableStyles.styles[0];
      assert.equal(parsed.numberFormats.get(172),'0.000');
      assert.equal(parsed.namedStyles[1].name,'');
      assert.equal(parsed.differentialFormats[0].alignment.textRotation,255);
      assert.equal(parsed.differentialFormats[0].numberFormat.code,'0.000');
      assert.deepEqual(style.elements.map(e=>e.type),regions);
      assert.equal(style.elements[5].dxfId,undefined);
      const applied=resolveXlsxTableStyle(parsed,undefined,'Coating records',false);
      assert.equal(applied.regions.firstRowStripe.size,2);
      assert.deepEqual(applied.regions.firstRowStripe.format,{});
      if(phase==='edited')assert.ok(parsed.cellFormats.some(f=>f.alignment?.textRotation===180));
    },s=>{s.apply({kind:'sheet.setRangeStyle',sheetId,range:'B4',style:{numberFormat:'0.00000',
      alignment:{textRotation:180,horizontal:'centerContinuous',vertical:'top'}}})});
  });
  test(profile+' / alignment and rotation boundaries, number format and table region diagnostics',()=>{
    const horizontal=['general','left','center','right','fill','justify','centerContinuous','distributed'];
    const vertical=['top','center','bottom','justify','distributed'];
    for(const [i,h] of horizontal.entries()){
      const v=vertical[i%5],rotation=[0,1,89,90,91,179,180,255][i];
      const z=edit(formatted,styles,'horizontal="left" vertical="center" textRotation="255"',
        'horizontal="'+h+'" vertical="'+v+'" textRotation="'+rotation+'"');
      combination(z,[styles],'alignment',{h,v,rotation},s=>{
        const f=styleModel(s).differentialFormats[0].alignment;
        assert.deepEqual([f.horizontal,f.vertical,f.textRotation],[h,v,rotation]);
      });
    }
    reject(formatted,styles,'type="wholeTable"','type="unknown"',/table style region/iu);
    reject(formatted,styles,'type="wholeTable" dxfId="0"','type="wholeTable" dxfId="1"',/dxfId/iu);
    reject(formatted,styles,'count="28"','count="29"',/count/iu);
    reject(formatted,styles,'textRotation="255"','textRotation="181"',/rotation/iu);
    reject(formatted,styles,'textRotation="255"','textRotation="254"',/rotation/iu);
    reject(formatted,styles,'<x:numFmt numFmtId="172" formatCode="0.000"/>','<x:numFmt numFmtId="172"/>',/format/iu);
    reject(formatted,styles,'<x:cellStyle xfId="1"','<x:cellStyle xfId="99"',/xfId/iu);
  });

  test(profile+' / shared autoformat flags and differential references at table, query and pivot hosts',()=>{
    const flags=' autoFormatId="5" applyNumberFormats="1" applyPatternFormats="0" applyBorderFormats="1"'+
      ' applyWidthHeightFormats="0" applyFontFormats="true" applyAlignmentFormats="false"';
    const expected={autoFormatId:5,applyNumberFormats:true,applyPatternFormats:false,applyBorderFormats:true,
      applyWidthHeightFormats:false,applyFontFormats:true,applyAlignmentFormats:false};
    const query='xl/cached-query.xml';
    const q=edit(family(originals['62'],strict),query,'<queryTable ','<queryTable'+flags+' ');
    capture(q,query,'walk');
    combination(q,[query],'autoFormat-query',expected,s=>{
      const target=s.ast().workbook.advancedData.queryTables.find(v=>v.partPath===query);
      assert.deepEqual(target.autoFormat,expected);
      assert.equal(target.execution,'blocked');
    });
    reject(q,query,'autoFormatId="5"','autoFormatId="-1"',/autoFormatId/u);
    const pivot='xl/pivotTables/compact-layout.xml';
    let report=edit(originals['90-'+profile],pivot,'<pivotTableDefinition ','<pivotTableDefinition'+flags+' ');
    report=edit(report,pivot,'<format action="blank">','<format dxfId="0">');
    report=edit(report,styles,'</x:styleSheet>','<x:dxfs count="1"><x:dxf><x:font><x:b/></x:font></x:dxf></x:dxfs></x:styleSheet>');
    capture(report,pivot,'walk');
    combination(report,[pivot,styles],'autoFormat-pivot',expected,s=>{
      const props=s.ast().workbook.advancedData.pivotTables.find(v=>v.partPath===pivot).properties;
      for(const [k,v] of Object.entries(expected))assert.equal(props[k],v);
    });
    const table='xl/tables/table1.xml';
    let copy=family(originals['104'],strict);
    if(strict){
      copy=edit(copy,page,'<x:legacyDrawing r:id="rIdVmlComments1"/>','');
      copy=edit(copy,'xl/worksheets/_rels/sheet1.xml.rels',/<Relationship Id="rIdVmlComments1"[^>]*\/>/u,'');
      delete copy['xl/drawings/vmlDrawing1.vml'];
    }
    const columnKeys=['headerRowDxfId','dataDxfId','totalsRowDxfId'];
    const tableKeys=[...columnKeys,'headerRowBorderDxfId','tableBorderDxfId','totalsRowBorderDxfId'];
    const attrs=names=>names.map(k=>k+'="0"').join(' ');
    copy=edit(copy,table,'<x:table ','<x:table '+attrs(tableKeys)+' ');
    copy=edit(copy,table,'<x:tableColumn ','<x:tableColumn '+attrs(columnKeys)+' ');
    copy=edit(copy,table,'<x:tableColumns ','<x:autoFilter ref="A3:C6"><x:filterColumn colId="0"><x:colorFilter dxfId="0"/>'+
      '</x:filterColumn></x:autoFilter><x:sortState ref="A4:C6"><x:sortCondition ref="B4:B6" sortBy="cellColor" dxfId="0"/>'+
      '</x:sortState><x:tableColumns ');
    for(const p of [table,page])capture(copy,p,'walk');
    combination(copy,[table,page],'table-format-ids',{tableKeys,columnKeys},s=>{
      const model=ws(s).tables[0];
      for(const k of tableKeys)assert.equal(model[k],0);
      for(const k of columnKeys)assert.equal(model.columns[0][k],0);
      assert.equal(model.filter.columns[0].criteria.differentialFormatId,0);
      assert.equal(model.sortState.conditions[0].differentialFormatId,0);
      assert.equal(ws(s).conditionalFormattingRules[0].dxfId,0);
    });
    reject(copy,table,'dataDxfId="0"','dataDxfId="4294967296"',/dataDxfId/u);
  });
}

for(const {profile,samples,record} of variants){
  test(profile+' / full-part ECMA and ISO attachment matrix, schema diagnostics and host coverage',{
    skip:ecma&&iso?false:'Set MOKREW_XLSX_SCHEMA_ROOT and MOKREW_XLSX_2026_SCHEMA_ROOT for local schema checks'
  },()=>{
    const helper=fileURLToPath(new URL('../xlsx-revision-text-schema.py',import.meta.url));
    const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',[helper,ecma,iso,profile],
      {input:JSON.stringify(samples),encoding:'utf8',maxBuffer:160*1024*1024});
    assert.equal(result.status,0,result.stderr);
    const [summary,checks]=JSON.parse(result.stdout);
    for(const [path,t,label,xml,valid] of checks){
      try{native(profile,path,xml,valid)}
      catch(e){throw new Error([profile,path,t,label,e.message].join(' '))}
    }
    summary.nativeChecks=checks.length;
    assert.equal(Object.keys(summary.hosts).filter(t=>t.startsWith('CT_')).length,43);
    for(const [t,h] of Object.entries(summary.hosts))if(t.startsWith('CT_'))assert.ok(h.valid&&h.invalid,t);
    record.schemas=summary;
  });
}
after(()=>{
  if(output&&variants.every(({record})=>record.schemas?.nativeChecks&&record.enums.length===21&&record.rounds.length>=16)){
    writeFileSync(output,JSON.stringify(stats,null,2)+'\n');
  }
});
