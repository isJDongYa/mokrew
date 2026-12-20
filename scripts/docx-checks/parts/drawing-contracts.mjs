import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';
import { installed, packageFile } from '../../document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8,strToU8} from 'fflate';
import {source,main,open,append,out,pack,sha,record,edit,at,attr,tree,exact} from './fixture.mjs';
import {makePackage,paragraph} from '../../docx-wml-roots.mjs';
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { validateOoxmlSchema,ooxmlSchemaProfile,readOoxmlSchemaDefinition } = await installed('document/dist/opc/ooxml/schemaValidation.js');
// The schema resolver is registered in the installed document module's
// WASM instance. A second copy cannot resolve the imports in a wrapper XSD.
const resolveDependency = createRequire(packageFile('document/package.json')).resolve;
const { XsdValidator, XmlDocument } = await import(pathToFileURL(resolveDependency('libxml2-wasm')));

const xsi='http://www.w3.org/2001/XMLSchema-instance',custom='urn:sample:typed-drawing';
const guid='{12345678-ABCD-0099-0000-000000000001}';
const control='<u:control xsi:type="a:CT_AnimationElementChoice"><a:chart bldStep="series" seriesIdx="4"/></u:control>';
const typed=(name,body='',props='')=>'<u:value xsi:type="a:'+name+'"'+props+'>'+body+'</u:value>';
function fixture(family,fragment,misplaced=false){
 const strict=family==='strict',root=strict?'http://purl.oclc.org/ooxml/':'http://schemas.openxmlformats.org/';
 const d=root+(strict?'drawingml/':'drawingml/2006/'),a=d+'main';
 const declarations=' xmlns:wp="'+d+'wordprocessingDrawing" xmlns:a="'+a+'" xmlns:u="'+custom+'" xmlns:xsi="'+xsi+'"';
 const anchor=(id,mark)=>'<w:p><w:r><w:drawing><wp:inline><wp:extent cx="800000" cy="120000"/><wp:docPr id="'+id+'" name="Figure '+id+'">'+
   (misplaced&&id===1?mark:'<a:extLst><a:ext uri="'+custom+'">'+mark+'</a:ext></a:extLst>')+
   '</wp:docPr><a:graphic><a:graphicData uri="'+a+'"><a:tbl><a:tblGrid><a:gridCol w="800000"/></a:tblGrid>'+
   '<a:tr h="120000"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Row '+id+'</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl>'+
   '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
 const file=makePackage(source,family,'document','<w:body>'+anchor(1,fragment)+anchor(2,control)+paragraph+'</w:body>','correct',declarations);
 const content=unzipSync(file.bytes),rel=root+(strict?'officeDocument/relationships':'officeDocument/2006/relationships');
 const rels='word/_rels/document.xml.rels';
 content[rels]=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
   '<Relationship Id="music" Type="'+rel+'/audio" Target="https://example.invalid/music.wav" TargetMode="External"/>'+
   '<Relationship Id="video" Type="'+rel+'/video" Target="https://example.invalid/movie.mp4" TargetMode="External"/>'+
   '<Relationship Id="wave" Type="'+rel+'/audio" Target="media/sample.wav"/></Relationships>');
 content['word/media/sample.wav']=Buffer.from('524946462600000057415645666d74201000000001000100401f0000401f00000100080064617461020000008080','hex');
 content['[Content_Types].xml']=strToU8(strFromU8(content['[Content_Types].xml']).replace('</Types>','<Override PartName="/word/media/sample.wav" ContentType="audio/wav"/></Types>'));
 return pack(content);
}
const check=(bytes,family)=>validateOoxmlSchema(new Map(Object.entries(unzipSync(bytes))),[{path:main,contentType:'application/xml'}],family);
const rows=[];
const fields=s=>{
 const values=[];let offset=0;
 while(offset!==undefined){
   const page=s.read({scope:'package',id:main,offset,limit:3}).word.part.drawingDeclarations;
   assert.ok(page);assert.equal(page.offset,offset);values.push(...page.items);
   offset=page.nextOffset;
   if(offset===undefined)assert.equal(values.length,page.total);
 }
 const first=values.filter(x=>x.path.includes('w:p[1]')),guard=values.filter(x=>x.path.includes('w:p[2]'));
 assert.ok(guard.some(x=>x.field==='seriesIdx'&&x.effective==='4'));
 return first;
};
const palette='bg1=lt1 tx1=dk1 bg2=lt2 tx2=dk2 accent1=accent1 accent2=accent2 accent3=accent3 accent4=accent4 accent5=accent5 accent6=accent6 hlink=hlink folHlink=folHlink'
 .replace(/=(\w+)/gu,'="$1"');
const clrMap='<a:clrMap '+palette+'/>';
const colors=['dk1','lt1','dk2','lt2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'];
const scheme='<a:clrScheme name="Local">'+colors.map(v=>'<a:'+v+'><a:srgbClr val="667788"/></a:'+v+'>').join('')+'</a:clrScheme>';
const faces='<a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/>';
const fonts='<a:fontScheme name="Print"><a:majorFont>'+faces+'</a:majorFont><a:minorFont>'+faces+'</a:minorFont></a:fontScheme>';
const fills='<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'.repeat(3);
const formats='<a:fmtScheme name="Style"><a:fillStyleLst>'+fills+'</a:fillStyleLst><a:lnStyleLst>'+'<a:ln/>'.repeat(3)+'</a:lnStyleLst>'+
 '<a:effectStyleLst>'+'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)+'</a:effectStyleLst><a:bgFillStyleLst>'+fills+'</a:bgFillStyleLst></a:fmtScheme>';
const theme='<a:themeElements>'+scheme+fonts+formats+'</a:themeElements>';
for(const family of ['strict','transitional']){
 const strict=family==='strict',a=strict?'http://purl.oclc.org/ooxml/drawingml/main':'http://schemas.openxmlformats.org/drawingml/2006/main';
 const wp=a.replace(/main$/u,'wordprocessingDrawing');
 const profile=ooxmlSchemaProfile(family);
 const schemaURL=profile.paths.get(a);
 assert.ok(schemaURL);
 const schema=readOoxmlSchemaDefinition(schemaURL);
 const roots=['EG_Media','CT_Scale2D','CT_ColorMRU','CT_AnimationElementChoice','CT_AnimationGraphicalObjectBuildProperties','EG_TextGeometry','ST_ShapeID','CT_ColorMappingOverride','CT_ClipboardStyleSheet'];
 const refs={};
 for(const key of roots){
   const found=[];
   for(const location of profile.paths.values()){
     const host=readOoxmlSchemaDefinition(location);
     if(host.includes(':'+key+'"')||host.includes('type="'+key+'"'))found.push(location.split('/').at(-1));
   }
   refs[key]=found;
   assert.ok(schema.includes('name="'+key+'"'));
 }
 const counter=new Map();
 function run(ids,label,value,expect,replacement,options={}){
   const slug=family+'-'+label+'-'+(counter.get(label)??0);counter.set(label,(counter.get(label)??0)+1);
   const bytes=fixture(family,value,options.misplaced);
   writeFileSync(join(out,slug+'-input.docx'),bytes);
   const schema=check(bytes,family);
   assert.equal(schema.checkedParts,1);assert.equal(schema.invalidParts,expect?0:1,slug+' '+JSON.stringify(schema.issues).slice(0,370));
   const session=open('declarations.docx',bytes);
   try{
     const target=fields(session);
     if(options.foreign)assert.deepEqual(target,[]);
     if(label==='shapeID'&&expect){
       assert.equal(target[0].effective,target[0].raw.replace(/[ \t\r\n]+/gu,' ').trim());
     }
     if(!options.guardOnly){
       assert.ok(target.length,slug+' no projection');
       assert.equal(target.some(t=>t.state==='invalid'||t.state==='missing'),!expect,slug+' '+JSON.stringify(target).slice(0,480));
     }
     const defaults=Object.fromEntries(target.filter(t=>t.state==='default').map(t=>[t.field,t.effective]));
     for(const [field,word] of Object.entries(options.defaults??{}))assert.equal(defaults[field],word,slug+' '+field);
     const before=exact(at(tree(session.ast()),'docPr',wp));
     const neighbor=exact(at(tree(session.ast()),'docPr',wp,1));
     const input=readOoxmlArchive(bytes);
     append(session);
     const controls=fixture(family,replacement);
     const donor=open('replacement.docx',controls);
     const revised=structuredClone(at(tree(donor.ast()),'docPr',wp).children);donor.close();
     const outputs={};
     for(const mode of ['incremental','full']){
       for(const phase of ['peer','target']){
         const file=slug+'-'+phase+'-'+mode+'.docx';
         const data=phase==='peer'?compileDocxArchive(session.ast(),input,mode):edit(bytes,main,tree=>{at(tree,'docPr',wp).children=structuredClone(revised)},mode);
         assert.notEqual(sha(bytes),sha(data));
         const path=join(out,file);writeFileSync(path,data);const disk=readFileSync(path);
         const verify=check(disk,family);assert.equal(verify.invalidParts,phase==='target'?0:schema.invalidParts,slug+' '+phase+' '+JSON.stringify(verify.issues).slice(0,255));
         const cold=open(file,disk);
         try{
           const root=tree(cold.ast());
           assert.deepEqual(exact(at(root,'docPr',wp,1)),neighbor);
           const after=exact(at(root,'docPr',wp));
           if(phase==='peer'){assert.deepEqual(after,before);assert.deepEqual(fields(cold),target)}
           else {assert.notDeepEqual(after,before);assert.deepEqual(after[3],revised.map(exact));assert.ok(fields(cold).every(t=>!['missing','invalid'].includes(t.state)))}
           assert.equal(sha(unzipSync(disk)['word/media/sample.wav']),sha(unzipSync(bytes)['word/media/sample.wav']));
           outputs[phase+'-'+mode]=sha(disk);
         }finally{cold.close()}
       }
     }
     rows.push({name:slug,ids,family,expect,schema,group:options.group,foreign:options.foreign,input:sha(bytes),projection:target,outputs});
   }finally{session.close()}
 }
 const checkSet=(ids,tag,good,bad,defaults={})=>{
  assert.ok(good.length>1);
  for(const [i,value]of good.entries())run(ids,tag,value,true,good[(i+1)%good.length],{defaults:i===0?defaults:{}});
  for(const value of bad)run(ids,tag,value,false,good[0]);
 };
 const media=(name,id,mime)=>typed('CT_'+name,'',' r:link="'+id+'"'+(mime?' contentType="'+mime+'"':''));
 for(const [n,name,id,mime] of [[1,'AudioFile','music','audio/wav'],[2,'VideoFile','video','video/mp4'],[3,'QuickTimeFile','video',undefined]]){
   const link=' r:link="'+id+'"';
   checkSet([n],name,[media(name,id,mime),typed('CT_'+name,'<a:extLst/>',link)],
     [typed('CT_'+name),typed('CT_'+name,'<a:extLst/><a:extLst/>',link)]);
 }
 const st='<a:st track="0"/>',end='<a:end track="255" time="4294967295"/>';
 const cd=body=>typed('CT_AudioCD',body);
 checkSet([4,5],'audioCd',[cd(st+end),cd('<a:st track="3" time="7"/>'+end+'<a:extLst/>')],
   [cd(end),cd(end+st),cd(st+st+end),cd('<a:st/>'+end),cd('<a:st track="256"/>'+end),cd(st+'<a:end track="1" time="4294967296"/>')],{time:'0'});
 const video='<a:videoFile r:link="video"/>';
 checkSet([7],'video',[video,'<a:videoFile r:link="video" contentType="video/mp4"><a:extLst/></a:videoFile>'],['<a:videoFile/>']);
 run([7],'video-host',video,false,video,{misplaced:true});
 const ratio=(key,n,d)=>'<a:'+key+' n="'+n+'" d="'+d+'"/>';
 const scale=body=>typed('CT_Scale2D',body),sx=ratio('sx',1,2),sy=ratio('sy',3,4);
 checkSet([44,64],'scale',[scale(sx+sy),scale(ratio('sx','-9223372036854775808','9223372036854775807')+sy)],
   [scale(sx),scale(sy+sx),scale('<a:sx n="1"/>'+sy),scale(sx+ratio('sy','9223372036854775808',1)),scale(sx+ratio('sy',3,'-9223372036854775809'))]);
 const history=items=>typed('CT_ColorMRU',items);
 checkSet([74],'mru',[history(''),history('<a:srgbClr val="114477"/><a:schemeClr val="accent1"/><a:prstClr val="green"/>')],[history('<a:solidFill/>')]);
 const element=s=>typed('CT_AnimationElementChoice',s);
 const chart=step=>element('<a:chart bldStep="'+step+'"/>');
 checkSet([97,100,101],'chart',['category','ptInCategory','series','ptInSeries','allPts','gridLegend'].map(chart).concat(
   element('<a:chart bldStep="series" categoryIdx="-2147483648" seriesIdx="2147483647"/>')),
   [element('<a:chart/>'),chart('invalid'),element('<a:chart bldStep="series" seriesIdx="2147483648"/>'),element('<a:dgm/><a:chart bldStep="series"/>')],{categoryIdx:'-1',seriesIdx:'-1'});
 checkSet([98,99,101],'diagram',[element('<a:dgm/>'),element('<a:dgm bldStep="sp"/>'),element('<a:dgm bldStep="bg" id="'+guid+'"/>')],
   [element(''),element('<a:dgm bldStep="bad"/>'),element('<a:dgm id="000"/>')],{id:'{00000000-0000-0000-0000-000000000000}',bldStep:'sp'});
 const build=body=>typed('CT_AnimationGraphicalObjectBuildProperties',body);
 const diagram=v=>build('<a:bldDgm bld="'+v+'" rev="1"/>'),series=v=>build('<a:bldChart bld="'+v+'" animBg="false"/>');
 checkSet([102,103,104,105,109],'build-dgm',[build('<a:bldDgm/>'),...['allAtOnce','one','lvlOne','lvlAtOnce'].map(diagram)],
   [diagram('seriesEl'),diagram('bad'),build('<a:bldDgm rev="yes"/>'),build('')],{bld:'allAtOnce',rev:'false'});
 checkSet([102,106,107,108,109],'build-chart',[build('<a:bldChart/>'),...['allAtOnce','series','category','seriesEl','categoryEl'].map(series)],
   [series('one'),series('bad'),build('<a:bldChart animBg="yes"/>'),build('<a:bldDgm/><a:bldChart/>')],{bld:'allAtOnce',animBg:'true'});
 const token=s=>typed('ST_ShapeID',s);
 checkSet([246],'shapeID',[token(''),token('  Shape   \t 1  '),token('30000000000000000000000000000000')],[token('<a:t/>')]);
 const override=child=>typed('CT_ColorMappingOverride',child);
 const master='<a:masterClrMapping/>',map='<a:overrideClrMapping '+palette+'/>';
 checkSet([254,256],'mapping',[override(master),override(map)],[override(''),override(master+map),override('<a:masterClrMapping id="1"/>'),override('<a:masterClrMapping><a:t/></a:masterClrMapping>')]);
 const clip=body=>typed('CT_ClipboardStyleSheet',body);
 checkSet([261],'clip',[clip(theme+clrMap),clip(theme+clrMap.replace('accent1="accent1"','accent1="accent2"'))],[clip(theme),clip(clrMap+theme),clip(theme+clrMap.replace('bg1="lt1"','bg1="outside"'))]);
 const mgr='<a:themeManager/>';
 run([254,264],'manager',mgr,true,typed('CT_EmptyElement'));
 for(const v of ['<a:themeManager val="1"/>','<a:themeManager><a:extLst/></a:themeManager>'])run([254,264],'manager',v,false,mgr);
 run([264],'manager-host',mgr,false,mgr,{misplaced:true});
 const styles=body=>'<a:tblStyleLst def="'+guid+'">'+body+'</a:tblStyleLst>';
 checkSet([286,287],'table',[styles(''),styles('<a:tblStyle styleId="'+guid+'" styleName="Coral"/>')],['<a:tblStyleLst/>',styles('<a:t/>'),styles('').replace(guid,'bad')]);
 run([287],'table-host',styles(''),false,styles(''),{misplaced:true});
 // A foreign local name is permitted by the extension wildcard but does
 // not select one of the shared DrawingML declarations.
 for(const [id,name,actual] of [[7,'videoFile',video],[264,'themeManager',mgr],[287,'tblStyleLst',styles('')]])
   run([id],name+'-foreign','<u:'+name+'/>',true,actual,{guardOnly:true,foreign:true});
 // These two XSD groups have no WordprocessingML host. Validate the group
 // independently, then verify preservation and scoped replacement inside
 // the same document's legal DrawingML extension slot.
 const r=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
 const groups=[
   [6,'EG_Media',['<a:audioCd>'+st+end+'</a:audioCd>','<a:wavAudioFile r:embed="wave"/>',
     '<a:audioFile r:link="music"/>',video,'<a:quickTimeFile r:link="video"/>'],['','<a:audioFile/>','<a:audioFile r:link="music"/>'+video,'<u:videoFile r:link="video"/>']],
   [226,'EG_TextGeometry',['<a:custGeom><a:pathLst><a:path/></a:pathLst></a:custGeom>','<a:prstTxWarp prst="textPlain"/>'],
     ['','<a:custGeom/>','<a:prstTxWarp/>','<a:custGeom><a:pathLst/></a:custGeom><a:prstTxWarp prst="textPlain"/>','<u:prstTxWarp prst="textPlain"/>']],
 ];
 for(const [id,group,good,bad] of groups){
   const doc=XmlDocument.fromString('<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:a="'+a+'" targetNamespace="'+custom+'">'+
     '<xs:import namespace="'+a+'" schemaLocation="'+schemaURL+'"/>'+
     '<xs:element name="carrier"><xs:complexType><xs:group ref="a:'+group+'"/></xs:complexType></xs:element></xs:schema>');
   const validator=XsdValidator.fromDoc(doc);
   const body=text=>'<u:carrier>'+text+'</u:carrier>';
   try{
     for(const [i,fragment] of [...good,...bad].entries()){
       const value=XmlDocument.fromString('<u:carrier xmlns:u="'+custom+'" xmlns:a="'+a+'" xmlns:r="'+r+'">'+fragment+'</u:carrier>');
       let valid=true,message;
       try{validator.validate(value)}catch(e){valid=false;message=e.details?.[0]?.message??e.message}finally{value.dispose()}
       assert.equal(valid,i<good.length,group+' '+fragment+' '+message);
       run([id],group,body(fragment),true,body(good[(i+1)%good.length]),{guardOnly:true,group:{name:group,valid,message}});
     }
   }finally{validator.dispose();doc.dispose()}
 }
 writeFileSync(join(out,family+'-dependencies.json'),JSON.stringify(refs));
}
record('drawing',rows);
