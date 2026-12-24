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
// WM-36. Import the actual types. A separate optional attribute wrapper
// distinguishes absence from the empty string and from numeric zero. Host
// cardinality and native save behavior are tested by the part-level suites.
import assert from 'node:assert/strict';
import {resolve} from 'node:path';
import {sha} from '../docx-edition-inputs.mjs';
import {catalogs,saveReport,ParseOption,XmlDocument,XmlLibError,XsdValidator} from '../docx-declarations.mjs';

function domains(strict){
  const units=['mm','cm','in','pt','pc','pi'].map(unit=>'1.25'+unit);
  const broken=['1px','1 pt','1PT','1.pt','.5pt'];
  const plus=[...units,'0mm','003.05pc'],signed=[...plus,'-1pt','-0cm'];
  const unsigned=['0','+5','18446744073709551615'],badUnsigned=['-1','1.5','18446744073709551616'];
  const integer=['0','+4','-1','123456789012345678901234567890'];
  const fraction=['0%','12.5%','-1%','123%'];
  const wrongPercent=['1.%','1.2pt','50 %','5.0','+5%'];
  const scale=['0%','0001%','599%','600%'],badScale=['601%','-1%','5.1%','+1%'];
  const pair=(yes,no)=>({yes,no});
  const number=pair(integer,['1.5','0%','1pt','1e3']);
  const nonnegative=pair(unsigned,[...badUnsigned,'1pt']);
  const measure=pair([...unsigned,...plus],[...badUnsigned,...broken,'-3mm']);
  const signedMeasure=pair([...integer,...signed],[...broken,'1.25','0%']);
  const free=pair(['','0','text','中文📝','{label}'],[]);
  const atMost=n=>pair(['','0','字'.repeat(n),'a'.repeat(n-1)+'𠀀'],['a'.repeat(n+1)]);
  function hex(length){
    const text='aB'.repeat(length);
    return pair([text,text.toUpperCase(),'00'.repeat(length)],[text.slice(1),text+'FF',text.slice(1)+'G']);
  }
  return {
    LongHexNumber:hex(4),ShortHexNumber:hex(2),UcharHexNumber:hex(1),HexColorRGB:hex(3),Panose:hex(10),
    DecimalNumberOrPercent:pair([...fraction,...strict?[]:integer],[...wrongPercent,...strict?integer:[]]),
    DecimalNumber:number,UnqualifiedPercentage:number,UnsignedDecimalNumber:nonnegative,PixelsMeasure:nonnegative,
    EighthPointMeasure:nonnegative,PointMeasure:nonnegative,SignedTwipsMeasure:signedMeasure,SignedHpsMeasure:signedMeasure,
    HpsMeasure:measure,TwipsMeasure:measure,UniversalMeasure:pair(signed,[...broken,'0']),
    PositiveUniversalMeasure:pair(plus,[...broken,'-2pt','0']),
    MeasurementOrPercent:pair([...signed,...fraction,...strict?[]:integer],[...broken,'-4.5',...strict?integer:[]]),
    DateTime:pair(['2000-02-29T00:00:00','2012-04-01T08:30:10.25+08:00','2012-01-01T00:00:00Z'],
      ['1900-02-29T00:00:00Z','2020-01-01','0','2024-01-01T12:70:00']),
    MacroName:atMost(33),FFHelpTextVal:atMost(256),FFStatusTextVal:atMost(140),FFName:atMost(65),
    TextScale:pair([...scale,...strict?[]:['0','599','600']],[...badScale,'601','-1',...strict?['0','50']:[]]),
    TextScalePercent:pair(scale,[...badScale,'0']),TextScaleDecimal:pair(['0','1','600'],['-1','601','1.1','0%']),
    HexColor:pair(['auto','000000','fF00A1'],['Auto','transparent','FF001','ff001122','0']),
    Guid:pair(['{00000000-1111-2222-3333-44445555AAAA}'],
      ['{00000000-1111-2222-3333-44445555aaaa}','00000000-1111-2222-3333-44445555AAAA','{}']),
    OnOff:pair(['true','false','0','1',...strict?[]:['on','off']],['yes','TRUE','2',...strict?['on','off']:[]]),
    XmlName:pair(['x','名','a'.repeat(255)],['','0','x:tag','a b','a'.repeat(256)]),
    Cnf:pair(['010101010101','000000000000'],['0'.repeat(11),'0'.repeat(13),'0'.repeat(11)+'2']),
    Percentage:pair(fraction,[...wrongPercent,'0']),PositivePercentage:pair(['0%','1.23%','101%'],['-1%','0',...wrongPercent]),
    FixedPercentage:pair(['-100%','0%','100%','-2.25%'],['-101%','101%','2.123%','0']),
    PositiveFixedPercentage:pair(['0%','2.25%','100%'],['-1%','101%','2.123%','0']),
    Lang:free,String:free,Xstring:free,DocType:free,MailMergeDataType:free,ColorType:free
  };
}

const option=ParseOption.XML_PARSE_NONET|ParseOption.XML_PARSE_NO_XXE;
const namespace={w:'wml.xsd',s:'shared-commonSimpleTypes.xsd'};
function suite({read,profile,code}){
  const elements=[],imports=[],prefixes=[],types=[];
  for(const [prefix,file]of Object.entries(namespace)){
    const doc=read(file);
    prefixes.push('xmlns:'+prefix+'="'+doc.namespace+'"');
    imports.push('<xsd:import namespace="'+doc.namespace+'" schemaLocation="'+profile.paths.get(doc.namespace)+'"/>');
    for(const node of doc.root.children.filter(n=>n.kind==='simpleType')){
      const key=prefix+'_'+node.attr.name;
      const type=prefix+':'+node.attr.name;
      const values=node.children[0].children.filter(c=>c.kind==='enumeration').map(c=>c.attr.value);
      assert.equal(values.length,new Set(values).size,type);
      types.push({file,key,type,name:node.attr.name.slice(3),line:node.line,values});
      elements.push('<xsd:element name="'+key+'"><xsd:complexType><xsd:attribute name="v" type="'+type+'"/></xsd:complexType></xsd:element>');
    }
  }
  const xml='<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema" '+prefixes.join(' ')+'>'+imports.join('')+elements.join('')+'</xsd:schema>';
  const schema=XmlDocument.fromString(xml,{option,url:'simple-'+code+'.xsd'});
  try{return {types,validator:XsdValidator.fromDoc(schema),wrapper:sha(xml)};}
  finally{schema.dispose();}
}
function probe(validator,row,value,expected){
  const attr=value===undefined?'':' v="'+value.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('"','&quot;')+'"';
  const xml='<'+row.key+attr+'/>';
  const doc=XmlDocument.fromString(xml,{option});
  let valid=true;
  try{validator.validate(doc);}
  catch(error){
    if(!(error instanceof XmlLibError)||!error.details?.length)throw error;
    for(const issue of error.details){
      assert.equal(issue.xpath,'/'+row.key);
      assert.ok(issue.message.includes("attribute 'v'"),issue.message);
    }
    valid=false;
  }finally{doc.dispose();}
  assert.equal(valid,expected,row.code+' '+row.type+' '+JSON.stringify(value));
}
const out=resolve(process.argv[2]),rows=[];
for(const catalog of catalogs(process.argv[3])){
  const {code}=catalog,{types,validator,wrapper}=suite(catalog),table=domains(catalog.family==='strict');
  try{
    const [count,enums]={ES:[128,745],ET:[138,783],IS:[129,861],IT:[139,900]}[code];
    assert.equal(types.length,count);
    assert.equal(types.reduce((sum,t)=>sum+t.values.length,0),enums);
    for(const {file,key,name,type,line,values}of types){
      const row={code,file,key,type,line,wrapper};
      const pair=values.length?{yes:values,no:['unlisted-value','0','']} :table[name];
      assert.ok(pair,type);
      const accepted=new Set(pair.yes),rejected=new Set(pair.no.filter(v=>!accepted.has(v)));
      if(!accepted.has(''))rejected.add('');
      if(!accepted.has('0'))rejected.add('0');
      probe(validator,row,undefined,true);
      for(const value of accepted)probe(validator,row,value,true);
      for(const value of rejected)probe(validator,row,value,false);
      rows.push({...row,enumerations:values.length,omitted:true,zero:accepted.has('0'),empty:accepted.has(''),
        accepted:[...accepted],rejected:[...rejected]});
    }
  }finally{validator.dispose();}
}
saveReport(out,'simple-domains',rows);
