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
import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {spawnSync} from 'node:child_process';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const root=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const load=file=>import(pathToFileURL(resolve(root,file+'.js')).href);
const runtime='growth.document.xlsx/dist/engine/xlsxRuntime/';
const {createEmptyXlsxDocumentSession:blank,createXlsxDocumentSession:open}=await load(runtime+'session');
const {parseXlsxWorksheetConditionalFormatting:cf}=await load(runtime+'spreadsheet/conditionalFormatting');
const {parseXlsxWorksheetDataValidations:dv}=await load(runtime+'spreadsheet/dataValidation');
const {parseOoxmlXml,serializeOoxmlXml,visitOoxmlElements}=await load('document/dist/opc/ooxml/xmlAst');
const ecma=process.env.MOKREW_XLSX_SCHEMA_ROOT, iso=process.env.MOKREW_XLSX_2026_SCHEMA_ROOT;
const first='workbook:sheet:1',page='xl/worksheets/sheet1.xml';
const transition='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const standard='http://purl.oclc.org/ooxml/spreadsheetml/main';
const words=s=>s.split(' ');
const operators=words('between notBetween equal notEqual lessThan lessThanOrEqual greaterThan greaterThanOrEqual');
const validation=words('none whole decimal list date time textLength custom');
const ime=words('noControl off on disabled hiragana fullKatakana halfKatakana fullAlpha halfAlpha fullHangul halfHangul');
const errors=words('stop warning information');
const icons=words('3Arrows 3ArrowsGray 3Flags 3TrafficLights1 3TrafficLights2 3Signs 3Symbols 3Symbols2 4Arrows 4ArrowsGray 4RedToBlack 4Rating 4TrafficLights 5Arrows 5ArrowsGray 5Rating 5Quarters');
const periods=words('today yesterday tomorrow last7Days thisMonth lastMonth nextMonth thisWeek lastWeek nextWeek');
const textTypes={containsText:'containsText',notContainsText:'notContains',beginsWith:'beginsWith',endsWith:'endsWith'};
const sets=(items,key,values)=>assert.deepEqual(new Set(items.map(r=>r[key]).filter(v=>v!==undefined)),new Set(values),key);
const xml=(key,value)=>'<'+key+'>'+value+'</'+key+'>';
function worksheet(ns){
  const rows=[];
  const add=(type,extra='',children='')=>rows.push('<cfRule type="'+type+'" priority="'+(rows.length+1)+'" '+extra+'>'+children+'</cfRule>');
  add('expression','stopIfTrue="1"',xml('formula','A1&gt;0'));
  for(const op of operators)add('cellIs','operator="'+op+'"',xml('formula','0')+(/between/iu.test(op)?xml('formula','1'):''));
  add('colorScale','',xml('colorScale','<cfvo type="percentile" val="10"/><cfvo type="formula" val="$B$1"/>'+
    '<cfvo type="percent" val="90"/><color rgb="FF000000"/><color rgb="FF668899"/><color rgb="FFFFFFFF"/>'));
  add('dataBar','',xml('dataBar','<cfvo type="min"/><cfvo type="max"/><color rgb="FF123456"/>'));
  for(const icon of icons)add('iconSet','','<iconSet'+(icon==='3TrafficLights1'?'':' iconSet="'+icon+'"')+'>'+
    Array.from({length:Number(icon[0])},(_,i)=>'<cfvo type="num" val="'+i+'"'+(i===1?' gte="false"':'')+'/>').join('')+'</iconSet>');
  add('top10','rank="1"');
  for(const type of words('uniqueValues duplicateValues containsBlanks notContainsBlanks containsErrors notContainsErrors aboveAverage'))add(type);
  for(const [type,operator] of Object.entries(textTypes))add(type,'operator="'+operator+'" text="abc"');
  for(const period of periods)add('timePeriod','timePeriod="'+period+'"');
  const rules=[...validation,...operators.map(()=> 'whole')].map((type,i)=>{
    const op=operators[i-validation.length]??'between';
    const criteria=type==='none'?'':type==='list'?xml('formula1','"A,B,C"'):type==='custom'?xml('formula1','B1&gt;1'):
      xml('formula1','1')+(/between/iu.test(op)?xml('formula2','5'):'');
    return '<dataValidation sqref="B'+(i+1)+' D'+(i+1)+'" '+(i===0?'':'type="'+type+'" errorStyle="'+errors[i%3]+
      '" imeMode="'+ime[i%ime.length]+'" '+(!['list','custom'].includes(type)?'operator="'+op+'"':'')+
      ' showInputMessage="1" showErrorMessage="1" promptTitle="Value" prompt="Choose" errorTitle="Invalid" error="Retry"')+
      '>'+criteria+'</dataValidation>';
  });
  return '<worksheet xmlns="'+ns+'"><sheetData/><conditionalFormatting sqref="A1:A2 C4:C6">'+rows.join('')+
    '</conditionalFormatting><dataValidations count="'+rules.length+'">'+rules.join('')+'</dataValidations></worksheet>';
}
function inspect(conditions,rules){
  assert.equal(conditions.length,50);
  assert.equal(rules.length,16);
  sets(conditions,'type',words('expression cellIs colorScale dataBar iconSet top10 uniqueValues duplicateValues containsText notContainsText beginsWith endsWith containsBlanks notContainsBlanks containsErrors notContainsErrors timePeriod aboveAverage'));
  sets(conditions,'operator',[...operators,...Object.values(textTypes)]);
  sets(conditions,'timePeriod',periods);
  sets(conditions.flatMap(item=>item.visual?.thresholds??[]),'type',words('num percent max min formula percentile'));
  sets(conditions.filter(item=>item.type==='iconSet').map(r=>r.visual),'iconSet',icons);
  const bar=conditions.find(r=>r.type==='dataBar').visual;
  assert.deepEqual([bar.minLength,bar.maxLength,bar.showValue],[10,90,true]);
  const icon=conditions.find(r=>r.visual?.iconSet==='3TrafficLights1').visual;
  assert.deepEqual([icon.reverse,icon.showValue,icon.percent,icon.thresholds[1].greaterThanOrEqual],[false,true,true,false]);
  assert.deepEqual(conditions[0].ranges,['A1:A2','C4:C6']);
  assert.equal(conditions[0].stopIfTrue,true);
  assert.equal(conditions[0].pivot,false);
  sets(rules,'type',validation);sets(rules,'imeMode',ime);sets(rules,'errorStyle',errors);sets(rules,'operator',operators);
  assert.deepEqual(rules[0].ranges,['B1','D1']);
  assert.deepEqual([rules[0].allowBlank,rules[0].showDropDown,rules[0].showInputMessage,rules[0].showErrorMessage],[false,false,false,false]);
}
function part(xml,ns){
  const element=parseOoxmlXml(xml).children.find(node=>node.kind==='element');
  return [cf(element,first,ns).rules,dv(element,first,ns).validations];
}
function sample(xml,strict){
  const seed=blank('rules.xlsx',{preview:false});
  const files=unzipSync(seed.serialize());
  seed.close();
  if(strict)for(const key of Object.keys(files))files[key]=strToU8(strFromU8(files[key]).replaceAll(transition,standard)
    .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships','http://purl.oclc.org/ooxml/officeDocument/relationships'));
  files[page]=strToU8(xml);
  return Buffer.from(zipSync(files));
}
// The base schema does not declare xr:uid. Project only the two MC
// attributes introduced for editor identity. Keep every standard rule,
// its order, children and all extLst content for the output check.
function forBaseSchema(bytes){
  const document=parseOoxmlXml(strFromU8(unzipSync(bytes)[page]));
  visitOoxmlElements(document,node=>{
    node.attributes=node.attributes.filter(({name})=>!(
      name.namespaceUri==='http://schemas.openxmlformats.org/markup-compatibility/2006'&&name.localName==='Ignorable'||
      name.namespaceUri==='http://schemas.microsoft.com/office/spreadsheetml/2014/revision'&&name.localName==='uid'));
  });
  return serializeOoxmlXml(document);
}
for(const strict of [true,false]){
  const label=strict?'Strict':'Transitional',ns=strict?standard:transition,input=worksheet(ns);
  function rewritten(){
    const output=[];
    inspect(...part(input,ns));
    const s=open('rules.xlsx',sample(input,strict),{preview:false});
    const check=doc=>{
      const sheet=doc.ast().worksheets.get(first);
      assert.equal(doc.ast().workbook.conformance,label.toLowerCase());
      inspect(sheet.conditionalFormattingRules,sheet.dataValidations);
    };
    try{
      check(s);
      const initial=s.ast().worksheets.get(first);
      const rule=initial.dataValidations[1];
      s.apply({kind:'sheet.setDataValidation',sheetId:first,...rule,validationId:rule.id,promptTitle:'Updated'});
      const firstRule=initial.conditionalFormattingRules[0];
      s.apply({kind:'sheet.setConditionalFormattingRule',sheetId:first,...firstRule,ruleId:firstRule.id,formulas:['A1>1']});
      for(const mode of ['incremental','full']){
        const saved=s.compile({mode}).bytes;
        output.push([mode,forBaseSchema(saved),true,true]);
        const doc=open('reopened.xlsx',saved,{preview:false});
        try{
          check(doc);
          const sheet=doc.ast().worksheets.get(first);
          assert.equal(sheet.dataValidations[1].promptTitle,'Updated');
          assert.deepEqual(sheet.conditionalFormattingRules[0].formulas,['A1>1']);
        }finally{doc.close();}
      }
    }finally{s.close();}
    return output;
  }
  test('S-32 '+label+' conditional and validation host enums, ordered children and two compilation modes',()=>{
    assert.equal(rewritten().length,2);
  });
  const helper = xml('formula','MAX(IF(ISBLANK($A$1:$A$64),&quot;&quot;,$A$1:$A$64))');
  const withHelpers = input.replace('<dataBar>',helper+'<dataBar>')
    .replace('<colorScale>',helper+'<colorScale>').replace('<iconSet>',helper+'<iconSet>');
  test('S-00 '+label+' retain imported visual helper formulas without authoring new predicates',()=>{
    const text = 'MAX(IF(ISBLANK($A$1:$A$64),"",$A$1:$A$64))';
    const source = withHelpers.replaceAll(helper,helper.replace('<formula>','<formula xml:space="preserve">'));
    const s=open('visual-helpers.xlsx',sample(source,strict),{preview:false});
    const check=(doc,showValue)=>{
      const rules=doc.ast().worksheets.get(first).conditionalFormattingRules;
      const aux=rules.filter(r=>r.visual&&r.formulas.length);
      assert.deepEqual(aux.map(r=>r.type),['colorScale','dataBar','iconSet']);
      for(const r of aux){
        assert.deepEqual(r.formulas,[text]);
        assert.equal(r.visual.kind,r.type);
      }
      assert.equal(aux[1].visual.showValue,showValue);
      return aux[1];
    };
    try{
      const bar=check(s,true);
      const edit={...bar,kind:'sheet.setConditionalFormattingRule',sheetId:first,ruleId:bar.id,
        formulas:undefined,visual:{...bar.visual,showValue:false}};
      assert.throws(()=>s.apply({...edit,formulas:['1+1']}),/visual payload/);
      assert.throws(()=>s.apply({...edit,ruleId:undefined,formulas:[text]}),/visual payload/);
      assert.equal(s.state().dirty,false);
      s.apply(edit);
      check(s,false);
      assert.ok(s.undo());check(s,true);
      assert.ok(s.redo());check(s,false);
      for(const mode of ['incremental','full']){
        const saved=s.compile({mode}).bytes;
        const xml=strFromU8(unzipSync(saved)[page]);
        assert.equal(xml.match(/<formula xml:space="preserve">/gu)?.length,3);
        const next=open('reopened.xlsx',saved,{preview:false});
        try{check(next,false);}finally{next.close();}
      }
    }finally{s.close();}
  });
  test('S-00 '+label+' copied visual helpers use the source range anchor',()=>{
    const bar='<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF123456"/></dataBar>';
    const base='<worksheet xmlns="'+ns+'"><sheetData><row r="2"><c r="A2"><v>7</v></c></row></sheetData>'+
      '<conditionalFormatting sqref="A1:A3"><cfRule type="dataBar" priority="1">'+
      '<formula>MAX(A1:A3)+$C$1</formula>'+bar+'</cfRule></conditionalFormatting></worksheet>';
    const s=open('relative-helpers.xlsx',sample(base,strict),{preview:false});
    const inspect=t=>t.ast().worksheets.get(first).conditionalFormattingRules.map(r=>[r.ranges[0],r.formulas[0]]);
    const original=[['A1:A3','MAX(A1:A3)+$C$1']];
    const expected=[...original,['E5','MAX(E5:E7)+$C$1']];
    try{
      assert.deepEqual(inspect(s),original);
      s.apply({kind:'sheet.copyCell',sourceSheetId:first,destinationSheetId:first,
        sourceCell:'A2',destinationCell:'E5',paste:'all'});
      assert.deepEqual(inspect(s),expected);
      assert.ok(s.undo());assert.deepEqual(inspect(s),original);
      assert.ok(s.redo());assert.deepEqual(inspect(s),expected);
      for(const mode of ['incremental','full']){
        const next=open('reopened.xlsx',s.compile({mode}).bytes,{preview:false});
        try{assert.deepEqual(inspect(next),expected);}finally{next.close();}
      }
    }finally{s.close();}
  });
  const cases=[
    ['all',input,true,true],
    ['default collection',input.replace(' count="16"',''),true,true],
    ['missing rule type',input.replace(' type="expression"',''),true,false],
    ['wrong count',input.replace(' count="16"',' count="17"'),true,true],
    ['empty validation',input.replace(/<dataValidations .+<\/dataValidations>/u,'<dataValidations/>')],
    ['missing validation scope',input.replace(' sqref="B1 D1"','')],
    ['late visual formula',input.replace('</dataBar>','</dataBar>'+helper)],
    ['too many visual formulas',input.replace('<dataBar>',helper.repeat(4)+'<dataBar>')],
    ['missing priority',input.replace(' priority="1"','')],
    ['empty formatting',input.replace(/<conditionalFormatting .+<\/conditionalFormatting>/u,'<conditionalFormatting/>')],
    ['missing threshold type',input.replace(' type="min"','')],
    ['short data bar',input.replace('<cfvo type="max"/>','')],
    ['short scale',input.replace('<color rgb="FF668899"/><color rgb="FFFFFFFF"/>','')],
    ['short icon set',input.replace(/<iconSet iconSet="3Arrows">.*?<\/iconSet>/u,'<iconSet><cfvo type="num" val="1"/></iconSet>')],
    ...['type="expression"','type="formula"','operator="containsText"','timePeriod="today"','iconSet="3Flags"',
      'imeMode="on"','errorStyle="warning"','type="decimal"','operator="between"'].map(attr=>{
        const at=attr==='operator="between"'?input.indexOf('<dataValidations'):0;
        return [attr,input.slice(0,at)+input.slice(at).replace(attr,attr.split('=')[0]+'="invalid"')];
    }),
  ];
  test('S-32 '+label+' invalid enums, count, required attributes and visual cardinality',()=>{
    for(const [key,xml] of cases.slice(3)){
      assert.notEqual(xml,input,key);
      assert.throws(()=>part(xml,ns),undefined,key);
    }
    assert.equal(part(cases[2][1],ns)[0][0].type,undefined);
  });
  for(const [schema,title,index] of [[ecma,'Ecma',2],[iso,'ISO 2026',3]])if(schema)test('S-32 '+label+' '+title+' worksheet XSD controls',()=>{
    const xsd=resolve(schema,strict?'schema1':'schema4','sml.xsd');
    const worksheets=[...cases,...rewritten(),['ordered visual helper formulas',withHelpers,true,true],
      ['reversed formulas',input.replace('<formula1>1</formula1><formula2>5</formula2>','<formula2>5</formula2><formula1>1</formula1>')],
      ['misplaced color',input.replace('<cfvo type="max"/><color rgb="FF123456"/>','<color rgb="FF123456"/><cfvo type="max"/>')],
      ['wrong order',input.replace('<cfvo type="percentile" val="10"/>','<color rgb="FFFFFFFF"/><cfvo type="percentile" val="10"/>')]];
    if(index===3){
      // The 2026 attachment has seven unrelated declaration errors in
      // each profile. Verify their exact class instead of repairing the XSD.
      const code=`
import sys,json,xmlschema
schema=xmlschema.XMLSchema10(sys.argv[1],validation='lax',allow='local',use_fallback=False)
errors=[error.message for error in schema.all_errors]
assert len(errors)==7 and sum('xml:space' in e for e in errors)==5, errors
assert all(sum('default value '+repr(v) in e for e in errors)==1 for v in ('true','false')), errors
rules=schema.types['CT_CfRule'].attributes
assert rules['type'].use=='required' and rules['rank'].default=='0'
group=schema.types['CT_DataValidations'].attributes
assert all(group[k].default=='0' for k in ('count','xWindow','yWindow'))
for key,data,valid in json.load(sys.stdin):
    issues=list(schema.iter_errors(data,use_defaults=False))
    if (not issues)!=valid: raise ValueError((key,issues))
`;
      const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,xsd],{
        input:JSON.stringify(worksheets.map(item=>[item[0],item[1],!!item[index]]))});
      assert.equal(result.status,0,String(result.stderr));
      return;
    }
    for(const item of worksheets){
      const result=spawnSync('xmllint',['--nonet','--noout','--schema',xsd,'-'],{input:item[1]});
      assert.equal(result.status,item[index]?0:3,item[0]+' '+String(result.stderr));
    }
  });
}
