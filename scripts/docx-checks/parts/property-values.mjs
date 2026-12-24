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
// Seed each package from an unmodified local document. Exercise live and saved
// projections through the same paged agent API, including invalid retained input.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strToU8,strFromU8} from 'fflate';
import {open,source,out,pack,append,act,record,sha,edit,nodes,attr,tree} from './fixture.mjs';
import {makePackage} from '../../docx-wml-roots.mjs';
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const pkg='http://schemas.openxmlformats.org/package/2006/relationships';
const prefix='application/vnd.openxmlformats-officedocument.';
const uuid='{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';
const valueTypes='variant vector array blob oblob empty null i1 i2 i4 i8 int ui1 ui2 ui4 ui8 uint r4 r8 decimal lpstr lpwstr bstr date filetime bool cy error stream ostream storage ostorage vstream clsid'.split(' ');
const vectors='variant i1 i2 i4 i8 ui1 ui2 ui4 ui8 r4 r8 lpstr lpwstr bstr date filetime bool cy error clsid'.split(' ');
const arrays='variant i1 i2 i4 int ui1 ui2 ui4 uint r4 r8 decimal bstr date bool cy error'.split(' ');
const numbers={
 i1:['-128','-129'],i2:['32767','32768'],i4:['-2147483648','-2147483649'],i8:['9223372036854775807','9223372036854775808'],
 int:['2147483647','2147483648'],ui1:['255','256'],ui2:['65535','65536'],ui4:['4294967295','4294967296'],
 ui8:['18446744073709551615','18446744073709551616'],uint:['0','-1'],r4:['-1.1E2','5F'],r8:['2.2e-5','2e'],
 decimal:['0.010','1e3'],bool:['1','yes'],cy:['0.0123','1.234'],error:['0x1ABcXf01','0x1234'],clsid:[uuid,'abc'],
 date:['2024-02-29T01:02:03Z','2023-02-29T01:02:03Z'],filetime:['2024-01-31T23:59:59+13:59','2024-02-31T23:59:59Z'],
};
function value(type,bad=false){
 const wrap=(t,txt='',a='')=>'<v:'+t+a+'>'+txt+'</v:'+t+'>';
 if(type==='variant')return wrap(type,bad?'':value('i2'));
 if(type==='array'||type==='vector')return series(type,bad?'wrong':'variant');
 if(['lpwstr','lpstr','bstr'].includes(type))return wrap(type,bad?'<v:bool>1</v:bool>':'字 003');
 if(type==='null'||type==='empty')return wrap(type,bad?'<v:empty/>':'',bad?' unexpected="1"':'');
 if(numbers[type])return wrap(type,numbers[type][Number(bad)]);
 return wrap(type,bad?'%':'AQID',type==='vstream'?' version="'+(bad?'x':uuid)+'"':'');
}
function series(type,base){
 return '<v:'+type+' baseType="'+base+'" '+(type==='vector'?'size="1"':'lBounds="-2" uBounds="-2"')+'>'+value(base==='wrong'?'i2':base)+'</v:'+type+'>';
}
const aliases={custom:'docProps/custom.xml',extended:'docProps/app.xml',data:'customXml/itemProps1.xml',
 bibliography:'customXml/item1.xml',library:'word/settings.xml',characteristics:'customXml/gate-characteristics.xml'};
const types={custom:prefix+'custom-properties+xml',extended:prefix+'extended-properties+xml',data:prefix+'customXmlProperties+xml',
 bibliography:'application/xml',library:prefix+'wordprocessingml.settings+xml',characteristics:'application/xml'};
function build(family,name,make){
 const strict=family==='strict', base=strict?'http://purl.oclc.org/ooxml/officeDocument/':'http://schemas.openxmlformats.org/officeDocument/2006/';
 const v={custom:base+(strict?'customProperties':'custom-properties'),extended:base+(strict?'extendedProperties':'extended-properties'),value:base+'docPropsVTypes',
   data:base+'customXml',library:strict?'http://purl.oclc.org/ooxml/schemaLibrary/main':'http://schemas.openxmlformats.org/schemaLibrary/2006/main',
   bibliography:base+'bibliography',characteristics:base+'characteristics',word:strict?'http://purl.oclc.org/ooxml/wordprocessingml/main':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'};
 const parts=unzipSync(makePackage(source,family).bytes);
 const typesKey='[Content_Types].xml';
 function add(key,xml) {
   const filename=aliases[key],role={custom:strict?'customProperties':'custom-properties',extended:strict?'extendedProperties':'extended-properties',
     data:'customXmlProps',bibliography:'customXml',library:'settings',characteristics:'customXml'}[key];
   const rels=key==='custom'||key==='extended'?'_rels/.rels':key==='data'?'customXml/_rels/item1.xml.rels':'word/_rels/document.xml.rels';
   const prior=parts[rels]?strFromU8(parts[rels]):'<Relationships xmlns="'+pkg+'"></Relationships>';
   parts[rels]=strToU8(prior.replace('</Relationships>','<Relationship Id="r'+key+'" Type="'+base+'relationships/'+role+'" Target="/'+filename+'"/></Relationships>'));
   parts[filename]=strToU8(xml);
   parts[typesKey]=strToU8(strFromU8(parts[typesKey]).replace('</Types>','<Override PartName="/'+filename+'" ContentType="'+types[key]+'"/></Types>'));
 }
 if(name==='data')add('bibliography','<b:Sources xmlns:b="'+v.bibliography+'"/>');
 add(name,make(v));
 return pack(parts);
}
const rows=[];
function view(s,file){
 const items=[];
 let offset=0,page;
 do {
   page=s.read({scope:'package',id:file,offset,limit:7}).word.part.propertyValues;
   assert.ok(page,file);
   assert.equal(page.offset,offset);
   items.push(...page.items.map(({sourceSpan,...value})=>value));
   offset=page.nextOffset;
 }while(offset!==undefined);
 assert.equal(items.length,page.total);
 return {kind:page.kind,items,issues:page.issues};
}
const code=(prefix,n)=>prefix+'-'+String(n).padStart(3,'0');
const codes=(prefix,...n)=>n.map(i=>code(prefix,i));
function run(name,ids,key,make,verify,bad=false){
 const file=aliases[key];
 if(process.env.MOKREW_DOCX_PROPERTY_CASE&&!name.startsWith(process.env.MOKREW_DOCX_PROPERTY_CASE))return;
 for(const family of ['strict','transitional']){
   const slug=family+'-'+name,bytes=build(family,key,make);
   writeFileSync(join(out,slug+'-input.docx'),bytes);
   const s=open(slug+'.docx',bytes);
   try{
    assert.deepEqual(s.save(),bytes);
    const check=data=>validateOoxmlSchema(new Map(Object.entries(unzipSync(data))),[{path:file,contentType:types[key]}],family);
    const schema=check(bytes);
    if(!bad)assert.equal(schema.invalidParts,0,slug+' '+JSON.stringify(schema.issues));
    const before=view(s,file);assert.equal(before.kind,key);
    if(bad)assert.ok(before.issues.length,slug);
    else assert.deepEqual(before.issues,[],slug);
    const checked=verify(before,s);
    assert.ok(checked,slug);
    append(s);
    assert.deepEqual(view(s,file),before);
    if(key==='custom'&&!bad)act(s,{kind:'word.setCustomProperty',name:'Neighbor',valueType:'i4',value:408});
    if(name==='custom-unnamed'||name==='custom-maxpid'){
      act(s,{kind:'word.setCustomProperty',name:'Next',valueType:'i4',value:6});
      assert.equal(s.ast().container.properties.custom.find(item=>item.name==='Next').propertyId,name==='custom-unnamed'?4:3);
    }
    const expected=view(s,file);
    if(key==='custom'&&!bad)assert.equal(expected.items.find(x=>x.name==='i4')?.text,'408');
    const type=name.startsWith('value-')?name.slice(6):undefined;
    let changed;
    if(type&&Object.hasOwn(targets,type)){
      act(s,{kind:'word.setCustomProperty',name:'Target',valueType:type,value:targets[type]});
      assert.equal(s.ast().container.properties.custom.find(p=>p.name==='Target').value,targets[type]);
      changed=view(s,file);
      assert.deepEqual(changed.issues,[]);
      const item=changed.items.find(x=>x.name===type&&x.path.includes('property[1]'));
      assert.ok(item);
      assert.notEqual(item.text,before.items.find(x=>x.path===item.path)?.text);
      assert.equal(item.text,type==='bool'&&item.text==='0'?'0':String(targets[type]));
    }
    if(['array-bases','vector-bases'].includes(name))denied(s,'Test 0');
    const outputs={};
    for(const mode of ['incremental','full']){
      const path=join(out,slug+'-'+mode+'.docx');
      const fromAst=compileDocxArchive(s.ast(),readOoxmlArchive(bytes),mode);
      const planned=changed??expected;
      const rewrites=bad?[]:({
        extended:[['Manager',null,'南'],['i2',null,'12'],['lpstr',null,'编辑'],['blob',null,'AAEC']],
        bibliography:[['Last',null,'林'],['Corporate',null,'研究所'],['SourceType',null,'Patent'],['Sources','SelectedStyle','D']],
        data:[['schemaRef','uri','urn:example']],
        characteristics:[['characteristic','relation','le'],['characteristic','val','7']],
        library:[['schema','uri','urn:y'],['schema','schemaLocation','east.xsd']],
      })[key]??[];
      const observed=structuredClone(planned);
      const written=rewrites.length?edit(fromAst,file,root=>{
        for(const [node,attribute,value]of rewrites){
          const el=nodes(root,node)[0];assert.ok(el,node);
          const dst=attribute?attr(el,attribute):el.children.find(x=>x.kind==='text');
          const found=observed.items.find(x=>x.name===node);
          assert.equal(dst.value,attribute?found.attributes[attribute]:node==='blob'?'AQID':found.text,node);
          dst.value=value;
          if(attribute)found.attributes[attribute]=value;
          else {found.length=value.length;if(node!=='blob')found.text=value}
        }
      },mode):fromAst;
      writeFileSync(path,written);
      const disk=readFileSync(path),cold=open(slug+'.docx',disk);
      try{
        assert.notEqual(sha(bytes),sha(disk));
        assert.deepEqual(view(cold,file),observed);
        for(const [node,attribute,value]of rewrites){
          const el=nodes(tree(cold.ast(),file),node)[0];
          assert.equal(attribute?attr(el,attribute).value:el.children.find(x=>x.kind==='text').value,value);
        }
        assert.equal(check(disk).invalidParts,schema.invalidParts);
        assert.ok(cold.ast().word.blocks.some(block=>block.text==='Change'));
        outputs[mode]=sha(disk);
        if(mode==='incremental')outputs.direct=rewrites.length?rewrites:changed?[type,targets[type]]:type||name.endsWith('-bases')?'refused':undefined;
      }finally{cold.close()}
    }
    rows.push({name:slug,ids,file,bad,input:sha(bytes),schema,before,checked,outputs});
   }finally{s.close()}
 }
}
const prop=(label,number,content)=>'<property name="'+label+'" fmtid="'+uuid+'" pid="'+number+'">'+content+'</property>';
const custom=inner=>v=>'<Properties xmlns="'+v.custom+'" xmlns:v="'+v.value+'">'+prop('Neighbor',2,value('i4'))+inner+'</Properties>';
const fixture=(item)=>custom(prop('Target',3,item));
const invalid=(a)=>a.issues[0].path;
function denied(s,name='Target') {
 const prior=s.ast(),data=s.save(),state=s.state();
 assert.throws(()=>s.apply({kind:'word.setCustomProperty',name,valueType:'i4',value:9}),/自定义属性|标量覆盖/u);
 assert.strictEqual(s.ast(),prior);assert.deepEqual(s.save(),data);assert.deepEqual(s.state(),state);
 return true;
}
const targets={lpstr:'after',lpwstr:'字符',bstr:'串',i4:2147483647,r8:0.25,bool:false,filetime:'2025-12-03T02:18:13.123Z'};
for(const [i,t] of valueTypes.entries()){
 const ids=codes('VT',11+i,...({cy:[3],error:[4],empty:[5],null:[6],vector:[7],array:[8],variant:[9],vstream:[10]}[t]??[]));
 const payload=x=>t==='variant'?'<v:vector baseType="variant" size="1">'+x+'</v:vector>':x;
 run('value-'+t,ids,'custom',fixture(payload(value(t))),(data,s)=>{
   const target=data.items.find(x=>x.name===t&&x.path.includes('property[1]'));assert.ok(target,t);
   if(numbers[t])assert.equal(target.text,numbers[t][0]);
   if(t==='i8'||t==='ui8')assert.equal(s.ast().container.properties.custom.find(p=>p.name==='Target').value,numbers[t][0]);
   if(!Object.hasOwn(targets,t))denied(s);
   return target;
 });
 run('invalid-'+t,ids,'custom',fixture(payload(value(t,true))),invalid,true);
 run('misplaced-'+t,ids,'custom',fixture(payload('<bad:'+t+' xmlns:bad="urn:wrong"/>')),invalid,true);
}
for(const [type,bases,n]of [['vector',vectors,1],['array',arrays,2]]){
 const ids=codes('VT',n,n+6);
 run(type+'-bases',ids,'custom',custom(bases.map((base,i)=>prop('Test '+i,3+i,series(type,base))).join('')),a=>{
  const result=a.items.filter(x=>x.name===type).map(x=>x.attributes.baseType);
  assert.deepEqual(result,bases);return result;
 });
 run(type+'-unknown',ids,'custom',fixture(series(type,'wrong')),invalid,true);
 run(type+'-count',ids,'custom',fixture(series(type,'i2').replace('size="1"','size="2"').replace('uBounds="-2"','uBounds="3"')),invalid,true);
 run(type+'-missing',ids,'custom',fixture('<v:'+type+'/>'),invalid,true);
}
const customIds=codes('CP',1,2,3);
run('custom-root',customIds,'custom',custom(valueTypes.slice(1).map((t,i)=>prop('Test '+i,3+i,value(t))).join('')),a=>{
 const types=a.items.filter(x=>x.name==='property');assert.equal(types.length,34);return types.length;
});
run('custom-root-bad',customIds,'custom',v=>'<other xmlns="'+v.custom+'"/>',invalid,true);
for(const [name,payload]of [['pair',prop('Target',3,value('i1')+value('i2'))],['duplicate',prop('Target',2,value('i1'))],
 ['no-id','<property name="Target">'+value('i4')+'</property>'],['wrong-ns',prop('Target',3,'<bad:i4 xmlns:bad="urn:bad">7</bad:i4>')]]){
 run('custom-'+name,customIds,'custom',custom(payload),(a,s)=>denied(s)&&invalid(a),true);
}
const extended=v=>'<Properties xmlns="'+v.extended+'" xmlns:v="'+v.value+'">'+
 '<Template>A</Template><Manager>北</Manager><Company>B</Company><Pages>2</Pages><Words>4</Words><Characters>17</Characters><PresentationFormat>X</PresentationFormat>'+
 '<Lines>6</Lines><Paragraphs>4</Paragraphs><Slides>0</Slides><Notes>1</Notes><TotalTime>33</TotalTime><HiddenSlides>0</HiddenSlides><MMClips>0</MMClips><ScaleCrop>false</ScaleCrop>'+
 '<HeadingPairs>'+series('vector','variant')+'</HeadingPairs><TitlesOfParts>'+series('vector','lpstr')+'</TitlesOfParts><LinksUpToDate>1</LinksUpToDate>'+
 '<CharactersWithSpaces>20</CharactersWithSpaces><SharedDoc>false</SharedDoc><HyperlinkBase>local</HyperlinkBase><HLinks>'+series('vector','variant')+'</HLinks>'+
 '<HyperlinksChanged>false</HyperlinksChanged><DigSig>'+value('blob')+'</DigSig><Application>Desktop</Application><AppVersion>3</AppVersion><DocSecurity>0</DocSecurity></Properties>';
run('extended',codes('EP',1,2,3,4,5),'extended',extended,a=>{
 const names=a.items.filter(x=>x.path.split('/').length===3).map(x=>x.name);assert.equal(names.length,27);return names;
});
for(const [id,tag,rep] of [[1,'Properties','Other'],[2,'<Pages>2','<Pages>bad'],[3,'HeadingPairs','HeadingPairsBad'],[4,'TitlesOfParts','Other'],[5,'v:blob','v:oblob']]){
 run('extended-bad-'+id,codes('EP',id),'extended',v=>extended(v).replaceAll(tag,rep),invalid,true);
}

run('custom-unnamed',codes('CP',3),'custom',custom('<property fmtid="'+uuid+'" pid="3">'+value('ui8')+'</property>'),(a,s)=>{
 const unnamed=a.items.find(x=>x.name==='property'&&x.attributes.pid==='3');
 assert.ok(unnamed&&!Object.hasOwn(unnamed.attributes,'name'));
 assert.equal(a.items.find(x=>x.name==='ui8').text,'18446744073709551615');
 assert.deepEqual(s.ast().container.properties.custom.map(x=>x.name),['Neighbor']);return unnamed;
});
for(const [i,tag]of ['HeadingPairs','TitlesOfParts','DigSig'].entries()){
 const expects=tag==='DigSig'?value('blob'):series('vector',tag==='HeadingPairs'?'variant':'lpstr');
 run('extended-child-'+tag,codes('EP',3+i),'extended',v=>extended(v).replace('<'+tag+'>'+expects,'<'+tag+'>'+value('empty')),invalid,true);
}
const sourceTypes='ArticleInAPeriodical Book BookSection JournalArticle ConferenceProceedings Report SoundRecording Performance Art DocumentFromInternetSite InternetSite Film Interview Patent ElectronicSource Case Misc'.split(' ');
const people='<NameList><Person><Last>汪</Last><Last>余</Last><First>蓝</First><Middle>A</Middle></Person><Person><Last>North</Last></Person></NameList>';
const credits='Artist Author BookAuthor Compiler Composer Conductor Counsel Director Editor Interviewee Interviewer Inventor Performer ProducerName Translator Writer'.split(' ').map(n=>'<'+n+'>'+people+'</'+n+'>').join('');
const extra='AbbreviatedCaseNumber AlbumTitle BookTitle Broadcaster BroadcastTitle CaseNumber ChapterNumber City Comments ConferenceName CountryRegion Court Day DayAccessed Department Distributor Edition Guid Institution InternetSiteTitle Issue JournalName Medium Month MonthAccessed NumberVolumes Pages PatentNumber PeriodicalTitle ProductionCompany PublicationTitle Publisher RecordingNumber RefOrder Reporter ShortTitle StandardNumber StateProvince Station Theater ThesisType Title Type URL Version Volume Year YearAccessed'.split(' ').map(n=>'<'+n+'>North</'+n+'>').join('');
const bibliography=v=>'<Sources xmlns="'+v.bibliography+'" SelectedStyle="A" StyleName="B" URI="urn:style">'+sourceTypes.map((type,i)=>
 '<Source><Tag>v'+i+'</Tag><SourceType>'+type+'</SourceType>'+(i===0?'<Author>'+credits+'<Author><Corporate>水场</Corporate></Author><Performer><Corporate>North</Corporate></Performer></Author><LCID>zh-CN</LCID>'+extra:'')+'</Source>').join('')+'</Sources>';
const bibIds=codes('BI',1,2,3,4,5,6,7,8,9);
run('bibliography',bibIds,'bibliography',bibliography,a=>{
 assert.deepEqual(a.items.filter(x=>x.name==='SourceType').map(x=>x.text),sourceTypes);
 assert.equal(a.items.filter(x=>x.name==='NameList').length,16);
 assert.equal(a.items.filter(x=>x.name==='Corporate').length,2);
 assert.equal(a.items.filter(x=>x.name==='Person').length,32);
 assert.equal(a.items.find(x=>x.name==='Sources').attributes.StyleName,'B');
 return sourceTypes;
});
for(const [i,[a,b]] of [
 ['>Book<','>Unknown<'],[people,'<NameList/>'],['<Last>汪</Last>','<Middle>Early</Middle><Last>汪</Last>'],
 ['<Artist>','<Artist><Corporate>Wrong</Corporate>'],['<Performer>','<Performer><Corporate>Wrong</Corporate>'],['<Author>','<Author><Wrong/>'],
 ['<Source>','<Source><Artist/>'],['<Sources ','<Sources xmlns:x="urn:other" x:Unsupported="1" '],['<Source>','<Unknown/><Source>']
].entries())run('bibliography-bad-'+i,codes('BI',i+1),'bibliography',v=>bibliography(v).replace(a,b),invalid,true);
const data=v=>'<d:datastoreItem xmlns:d="'+v.data+'" d:itemID="'+uuid+'"><d:schemaRefs><d:schemaRef d:uri="urn:a"/><d:schemaRef d:uri="urn:b"/></d:schemaRefs></d:datastoreItem>';
run('data',codes('CX',1,2,3,4),'data',data,(a,s)=>{
 assert.equal(a.items[0].attributes.itemID,uuid);
 assert.deepEqual(a.items.filter(x=>x.name==='schemaRef').map(x=>x.attributes.uri),['urn:a','urn:b']);
 const store=s.ast().word.customXmlParts.find(x=>x.partPath==='customXml/item1.xml');
 assert.ok(store);assert.equal(store.storeItemId,uuid);assert.deepEqual(store.schemaUris,['urn:a','urn:b']);
 return a.items[0];
});
for(const [i,[a,b]]of [['d:uri="urn:a"',''],['<d:schemaRefs>','<d:schemaRefs><d:bad/>'],['d:itemID=','itemID='],['datastoreItem','wrongItem']].entries())
 run('data-bad-'+i,codes('CX',i+1),'data',v=>data(v).replaceAll(a,b),invalid,true);
const library=v=>'<w:settings xmlns:w="'+v.word+'" xmlns:t="'+v.library+'"><t:schemaLibrary><t:schema t:uri="urn:x" t:manifestLocation="book.xml" t:schemaLanguage="xsd" t:schemaLocation="north.xsd"/><t:schema/></t:schemaLibrary></w:settings>';
run('library',codes('CS',1,2,3),'library',library,a=>{
 const [one,two]=a.items.filter(x=>x.name==='schema');
 assert.equal(one.attributes.uri,'urn:x');assert.equal(one.attributes.schemaLocation,'north.xsd');
 assert.deepEqual(two.defaulted,['uri']);assert.equal(two.attributes.uri,'');return [one,two];
});
for(const [i,[a,b]]of [['t:uri','uri'],['<t:schema/>','<t:unexpected/>'],['xmlns:t="','xmlns:t="urn:wrong:']].entries())
 run('library-bad-'+i,codes('CS',i+1),'library',v=>library(v).replace(a,b),invalid,true);
const relations='ge le gt lt eq'.split(' ');
const characteristics=v=>'<additionalCharacteristics xmlns="'+v.characteristics+'">'+relations.map(t=>'<characteristic name="Water" relation="'+t+'" val="8" vocabulary="urn:north"/>').join('')+'</additionalCharacteristics>';
run('characteristics',codes('AC',1,2,3,4),'characteristics',characteristics,a=>{
 const values=a.items.filter(x=>x.name==='characteristic').map(x=>x.attributes.relation);
 assert.deepEqual(values,relations);return values;
});
for(const [i,[a,b]]of [['<characteristic ','<wrong/><characteristic '],['name="Water"',''],['relation="gt"','relation="gte"'],['additionalCharacteristics','unknown']].entries())
 run('characteristics-bad-'+i,codes('AC',i+1),'characteristics',v=>characteristics(v).replaceAll(a,b),invalid,true);
run('custom-maxpid',codes('CP',2,3),'custom',custom('<property fmtid="'+uuid+'" pid="2147483647" linkTarget="urn:mark">'+value('i2')+'</property>'),(a,s)=>{
 const found=a.items.find(x=>x.name==='property'&&x.attributes.pid==='2147483647');
 assert.equal(found.attributes.linkTarget,'urn:mark');
 const base=s.ast();
 for(const value of ['2024-04-31T10:22:22Z','2026-02-29T03:00:00Z','2026-01-01T00:55:55+15:15']){
   assert.throws(()=>s.apply({kind:'word.setCustomProperty',name:'NewTime',valueType:'filetime',value}),/自定义属性/u);
   assert.strictEqual(s.ast(),base);
 }
 return found;
});
const wrongHost=entry=>{assert.ok(entry.issues.some(i=>i.code==='unexpected-property-host'||i.code==='unexpected-child'));return invalid(entry)};
run('custom-wrong-host',codes('CP',1),'custom',extended,wrongHost,true);
run('extended-wrong-host',codes('EP',1),'extended',custom(''),wrongHost,true);
run('bibliography-wrong-host',codes('BI',8),'bibliography',v=>'<Sources xmlns="'+v.bibliography+'"><Source><Sources/></Source></Sources>',wrongHost,true);
run('characteristics-wrong-host',codes('AC',4),'characteristics',v=>'<additionalCharacteristics xmlns="'+v.characteristics+'"><additionalCharacteristics/></additionalCharacteristics>',wrongHost,true);
run('data-wrong-host',codes('CX',4),'data',v=>data(v).replace('<d:schemaRefs>','<d:schemaRefs><d:datastoreItem/>'),wrongHost,true);
run('library-wrong-host',codes('CS',3),'library',v=>library(v).replace('<t:schemaLibrary>','<t:schemaLibrary><t:schemaLibrary/>'),wrongHost,true);
record('property-values',rows);
