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
import { installed } from '../../document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync} from 'fflate';
import {source,main,open,out,pack,sha,record,append,edit,at,attr} from './fixture.mjs';
import {makePackage,paragraph} from '../../docx-wml-roots.mjs';
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { docxSharedValue } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/sharedValues.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const rows=[];
const names='Lang HexColorRGB Panose CalendarType Guid OnOff String XmlName UnsignedDecimalNumber TwipsMeasure VerticalAlignRun Xstring XAlign YAlign ConformanceClass UniversalMeasure PositiveUniversalMeasure Percentage FixedPercentage PositivePercentage PositiveFixedPercentage AlgClass CryptProv AlgType ColorType OnOff1 TrueFalse TrueFalseBlank'.split(' ');
const linkNamespace='http://schemas.openxmlformats.org/package/2006/relationships',chartPath='word/charts/chart1.xml';
const fragment=(tag,attributes)=>'<w:'+tag+' '+attributes+'/>';
const run=data=>'<w:p><w:r><w:rPr>'+data+'</w:rPr><w:t>Survey</w:t></w:r></w:p>';
const sdt=data=>'<w:sdt><w:sdtPr>'+data+'</w:sdtPr><w:sdtContent>'+paragraph+'</w:sdtContent></w:sdt>';
const frame=values=>'<w:p><w:pPr><w:framePr '+values+'/></w:pPr><w:r><w:t>Survey</w:t></w:r></w:p>';
const guard=run('<w:b/><w:lang w:val="it-IT"/>');
function build(family,index,value,control){
 const strict=family==='strict',base=strict?'http://purl.oclc.org/ooxml/':'http://schemas.openxmlformats.org/';
 const r=base+(strict?'officeDocument/relationships':'officeDocument/2006/relationships');
 const draw=base+(strict?'drawingml/':'drawingml/2006/'),a=draw+'main',pic=draw+'picture',chart=draw+'chart';
 const data=(uri,x)=>'<w:p><w:r><w:drawing><wp:inline><wp:extent cx="80000" cy="80000"/><wp:docPr id="8" name="Tile"/><a:graphic><a:graphicData uri="'+uri+'">'+x+'</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
 let declarations=' xmlns:c="'+chart+'" xmlns:wp="'+draw+'wordprocessingDrawing" xmlns:a="'+a+'" xmlns:pic="'+pic+'" xmlns:v="urn:schemas-microsoft-com:vml"';
 let tag='',attribute='val',root='document',inner='',extra,side,file=main;
 const direct=(name,attr='val',prefix='w:')=>{tag=name;attribute=attr;return prefix+attr+'="'+value+'"'};
 const leaf=name=>fragment(name,direct(name));
 if(index===1)inner=run(leaf('lang'));
 if(index===2)inner=run(leaf('color'));
 if(index===3){
  tag='panose1';file='word/fontTable.xml';side=['fontTable','application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml'];
  const word=base+(strict?'wordprocessingml/main':'wordprocessingml/2006/main');
  extra='<w:fonts xmlns:w="'+word+'"><w:font w:name="Tidal Sans">'+leaf(tag)+'</w:font></w:fonts>';
 }
 if(index===4)inner=sdt('<w:date>'+leaf('calendar')+'</w:date>');
 if(index===5){
  root='glossaryDocument';inner='<w:docParts><w:docPart><w:docPartPr><w:name w:val="Site"/>'+leaf('guid')+'</w:docPartPr><w:docPartBody>'+paragraph+'</w:docPartBody></w:docPart></w:docParts>';
 }
 if(index===6||index===26)inner=run(leaf('b'));
 if(index===7)inner=sdt(leaf('alias'));
 if(index===8)inner='<w:customXml '+direct('customXml','element')+'>'+paragraph+'</w:customXml>';
 if(index===9)inner=sdt(leaf('tabIndex'));
 if(index===10)inner=frame(direct('framePr','w'));
 if(index===11)inner=run(leaf('vertAlign'));
 if(index===12||index===17){
   side=['chart','application/vnd.openxmlformats-officedocument.drawingml.chart+xml'];file=chartPath;
   inner=data(chart,'<c:chart r:id="rSide"/>');
   const label=index===12?'<c:tx><c:v>'+value+'</c:v></c:tx>':'';
   if(index===12){tag='v';attribute=''}
   extra='<c:chartSpace xmlns:c="'+chart+'"><c:chart><c:plotArea><c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/>'+label+'</c:ser></c:pieChart></c:plotArea></c:chart>'+
     (index===17?'<c:printSettings><c:pageSetup '+direct('pageSetup','paperWidth','')+'/></c:printSettings>':'')+'</c:chartSpace>';
 }
 if(index===13||index===14)inner=frame(direct('framePr',index===13?'xAlign':'yAlign'));
 if(index===15)declarations+=' '+direct('document','conformance');
 if(index===16)inner=frame(direct('framePr','x'));
 if(index>=18&&index<=21){
  const k=['red','alphaOff','alphaMod','alpha'][index-18];
  const paint='<a:srgbClr val="771C03"><a:'+k+' '+direct(k,'val','')+'/></a:srgbClr>';
  inner=data(pic,'<pic:pic><pic:nvPicPr><pic:cNvPr id="8" name="Harbour"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill/><pic:spPr><a:solidFill>'+paint+'</a:solidFill></pic:spPr></pic:pic>');
 }
 if(index>=22&&index<=24){
   root='settings';inner=fragment('writeProtection',direct('writeProtection',['cryptAlgorithmClass','cryptProviderType','cryptAlgorithmType'][index-22]));
 }
 if(index===25||index===27||index===28){
   const attrs=index===28?'':direct('shape',index===25?'fillcolor':'print','');
   const handles=index===28?'<v:handles><v:h '+direct('h','switch','')+'/></v:handles>':'';
   inner='<w:p><w:r><w:pict><v:shape id="V1" '+attrs+'>'+handles+'</v:shape></w:pict></w:r></w:p>';
 }
 const withValue=(xml,replaceValue)=>{
  const marker=(attribute?attribute+'="'+value+'"':'<c:v>'+value+'</c:v>');
  assert.ok(xml.includes(marker),marker);
  return xml.replace(marker,attribute?attribute+'="'+replaceValue+'"':'<c:v>'+replaceValue+'</c:v>');
 };
 if(index===3)extra=extra.replace('</w:fonts>',withValue(extra.match(/<w:font .*?<\/w:font>/u)[0],control).replace('Tidal Sans','River Serif')+'</w:fonts>');
 else if(index===5)inner=inner.replace('</w:docParts>',withValue(inner.match(/<w:docPart>.*?<\/w:docPart>/u)[0],control).replace('Site','Reference')+'</w:docParts>');
 else if(index===12)extra=extra.replace('</c:pieChart>',withValue(extra.match(/<c:ser>.*?<\/c:ser>/u)[0],control).replaceAll('val="0"','val="1"')+'</c:pieChart>');
 else if(index===17)extra=extra.replace('<c:pageSetup ','<c:pageSetup paperHeight="'+control+'" ');
 else if(index>=22&&index<=24)inner+=withValue(inner,control).replace('writeProtection','documentProtection');
 else if(index!==15)inner+=withValue(inner,control).replace('id="V1"','id="V2"').replaceAll('id="8"','id="9"');
 const built=makePackage(source,family,root,root==='document'?'<w:body>'+inner+guard+'</w:body>':inner,'correct',declarations);
 const parts=unzipSync(built.bytes);
 if(root!=='document'){
  file=built.path;
  parts[main]=strToU8(strFromU8(parts[main]).replace('</w:body>',guard+'</w:body>'));
 }
 if(side){
  parts[file]=strToU8(extra);
  parts['[Content_Types].xml']=strToU8(strFromU8(parts['[Content_Types].xml']).replace('</Types>','<Override PartName="/'+file+'" ContentType="'+side[1]+'"/></Types>'));
  parts['word/_rels/document.xml.rels']=strToU8('<Relationships xmlns="'+linkNamespace+'"><Relationship Id="rSide" Type="'+r+'/'+side[0]+'" Target="'+file.slice(5)+'"/></Relationships>');
 }
 return {bytes:pack(parts),file,tag,attribute};
}
function fields(s,file){
 const items=[];let offset=0;
 while(offset!==undefined){
   const page=s.read({scope:'package',id:file,offset,limit:1}).word.part.sharedValues;
   assert.ok(page,file);assert.equal(page.offset,offset);
   items.push(...page.items);offset=page.nextOffset;
   if(offset===undefined)assert.equal(page.total,items.length);
 }
 return items;
}
const guid='{12345678-ABCD-0099-0000-000000000001}';
for(const family of ['strict','transitional']){
 const strict=family==='strict';
 function check(index,ok,bad){
  if(index>=22&&strict)return;
  const code='SV-'+String(index).padStart(3,'0'),type=names[index-1];
  for(const [i,value] of [...ok,...bad].entries()){
   const valid=i<ok.length;
   const slug=family+'-'+code+'-'+i;
   assert.equal(docxSharedValue(type,value,strict),valid,slug+' '+JSON.stringify(value));
   const control=index===5?'{88888888-AAAA-AAAA-AAAA-000000000999}':ok[0];
   const {bytes,file,tag,attribute}=build(family,index,value,control);
   writeFileSync(join(out,slug+'-input.docx'),bytes);
   const validate=data=>validateOoxmlSchema(new Map(Object.entries(unzipSync(data))),[{path:file,contentType:'application/xml'}],family);
   const schema=validate(bytes);
   assert.equal(schema.checkedParts,1,slug);
   if(value.includes('\x01')){
    assert.throws(()=>open('invalid.docx',bytes),undefined,slug);
    rows.push({name:slug,code,family,type,file,value,valid,schema,invalidXml:true});continue;
   }
   assert.equal(schema.invalidParts,valid?0:1,slug+' '+JSON.stringify(schema.issues).slice(0,290));
   function view(s,raw,expected){
    const entries=fields(s,file),owner=index===26?'ST_OnOff':'ST_'+type;
    assert.ok(fields(s,main).some(e=>e.type==='ST_Lang'&&e.raw==='it-IT'),'second reference');
    const matches=entries.filter(e=>e.type===owner&&e.status!=='default');
    const match=matches[0];
    if(index!==15){
     assert.ok(matches.length>=2,slug);
     assert.equal(matches[1].raw,control,slug+' control');
     assert.equal(matches[1].status,'valid');
    }
    const fallback=fields(s,main).find(e=>e.type==='ST_OnOff'&&e.status==='default');
    assert.equal(fallback?.effective,'true');
    assert.equal(match?.raw,raw);

    assert.ok(match,slug+' '+JSON.stringify(entries).slice(0,290));
    assert.equal(match.status,expected?'valid':'invalid',slug);
    if(index===26&&expected)assert.equal(match.member,'ST_OnOff1');
    if(index===10&&expected)assert.equal(match.unit,raw.match(/[a-z]{2}$/u)?.[0]??'twip');
    if(index>=16&&index<=21&&expected)assert.equal(match.unit,index<=17?raw.slice(-2):'%');
    return {...match,control:matches[1]?.raw,fallback:fallback.effective};
   }
   let s=open(slug+'.docx',bytes);
   try{
    assert.deepEqual(s.save(),bytes);
    const before=view(s,value,valid);
    let input=bytes,after=value;
    if(valid){
     after=ok[(i+1)%ok.length];assert.notEqual(value,after);
     input=edit(bytes,file,tree=>{
      const node=at(tree,tag);
      if(attribute)attr(node,attribute).value=after;
      else node.children=after?[{kind:'text',value:after}]:[];
     });
     assert.equal(validate(input).invalidParts,0,slug+' edit');
     s.close();s=open('edited.docx',input);
    }
    append(s);
    const next=view(s,after,valid),outputs={};
    for(const mode of ['incremental','full']){
     const path=join(out,slug+'-'+mode+'.docx');
     writeFileSync(path,compileDocxArchive(s.ast(),readOoxmlArchive(input),mode));
     const data=readFileSync(path);outputs[mode]=sha(data);assert.equal(validate(data).invalidParts,schema.invalidParts);
     const cold=open('reopened.docx',data);
     try{assert.deepEqual(view(cold,after,valid),next);assert.ok(cold.ast().word.blocks.some(b=>b.text==='Change'))}finally{cold.close()}
    }
    rows.push({name:slug,code,family,type,file,value,valid,schema,before,after:next,outputs});
   }finally{s.close()}
  }
 }
 const free=['','复核 Ångström 3',' A  B '],invalid=['A\x01B'];
 check(1,['en-US','zh-Hans','',...free.slice(1)],invalid);
 check(2,['000000','aB09fF','FFFFFF'],['00000','FFAA00FF','GG0000']);
 check(3,['00000000000000000000','020B0604020202020204'],['00','A'.repeat(22)]);
 check(4,'gregorian gregorianUs gregorianMeFrench gregorianArabic hijri hebrew taiwan japan thai korea saka gregorianXlitEnglish gregorianXlitFrench none'.split(' '),['missing']);
 check(5,[guid,guid.replace('ABCD','0000')],[guid.toLowerCase(),'invalid']);
 check(6,['true','false','1','0',...strict?[]:['on','off']],['True','2',...strict?['on','off']:[]]);
 check(7,free,invalid);
 check(8,['_','甲_1','Y'.repeat(255)],['','3A','a:b','Y'.repeat(256)]);
 check(9,['0','18446744073709551615','0000123','-0'],['18446744073709551616','-1','1e2']);
 check(10,['0','18446744073709551615','1mm','2.34pi','0in'],['-1','18446744073709551616','-1cm','1px']);
 check(11,['baseline','superscript','subscript'],['super']);
 check(12,free,invalid);
 check(13,['left','center','right','inside','outside'],['start']);
 check(14,['inline','top','center','bottom','inside','outside'],['middle']);
 check(15,['strict','transitional'],['hybrid']);
 const units=['mm','cm','in','pt','pc','pi'];
 check(16,units.map((u,i)=>(i%2?'-':'')+i+'.5'+u),['1px','+5mm','5.mm']);
 check(17,units.map((u,i)=>i+'.5'+u),['-5mm','9px']);
 check(18,['0%','-2.987%','200%'],['1.%','+8%','4px']);
 check(19,['-100%','0%','100%','34.56%','-100.01%'],['101%','-100.123%','1.777%']);
 check(20,['0%','0.1%','200%'],['-1%','.55%']);
 check(21,['0%','99.99%','100%','100.99%'],['-1%','101%','1.777%']);
 check(22,['hash','custom'],['hmac']);
 check(23,['rsaAES','rsaFull','custom'],['rsa']);
 check(24,['typeAny','custom'],['any']);
 check(25,['red','#2b4aa5',''],invalid);
 check(26,['on','off'],['yes']);
 check(27,['t','f','true','false'],['1','True']);
 check(28,['t','f','true','false','','True','False'],['1','FALSE']);
}
record('shared',rows);
