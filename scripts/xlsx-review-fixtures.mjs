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
import { readFileSync,writeFileSync,copyFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8,strToU8,unzipSync,zipSync } from 'fflate';
export const root=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','xlsx');
export const source=name=>readFileSync(join(root,name));
export const common='arch07-X417-73b932fb.xlsx';
export const family=f=> 'xlsx-39-'+f+'-calibration-schema.xlsx';
export const sheet='workbook:sheet:1',ledger='workbook:sheet:2';
export const first={product:'desktop-sheets',version:'12.1.29182',platform:'macos',language:'zh-CN',fonts:'device',purpose:'display'};
export const second={...first,product:'excel',version:'16.118.26121439'};
export const formula=(cell,text,id=sheet)=>({kind:'sheet.setCell',sheet:id,cell,value:null,formula:{kind:'normal',text}});
export const set=(cell,value,id=sheet)=>({kind:'sheet.setCell',sheet:id,cell,value});
export const picture=(cell,id=sheet)=>({kind:'sheet.insertCellImage',sheetId:id,cell,mimeType:'image/png',
  dataBase64:'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',alt:'review'});
export const part='xl/worksheets/sheet1.xml',other='xl/worksheets/ledger.xml';
export function patch(bytes,edits) {
  const parts=unzipSync(bytes);
  for(const [key,change] of Object.entries(edits)){
    const previous=strFromU8(parts[key]);
    const next=change(previous);
    if(next===previous)throw Error('No fixture change in '+key);
    parts[key]=strToU8(next);
  }
  return Buffer.from(zipSync(parts));
}
export function fixture(key) {
  if(['strict','transitional'].includes(key))return source(family(key));
  const locked='xl/worksheets/locked.xml';
  if(key==='saved')return readFileSync(join(process.env.MOKREW_XLSX_SAVED_BRANCH,'07-XB-06.xlsx'));
  if(key==='direct')return patch(fixture('saved'),{[locked]:xml=>xml
    .replace('<mc:AlternateContent><mc:Choice Requires="x">','')
    .replace('</mc:Choice><mc:Fallback><x:sheetData/></mc:Fallback></mc:AlternateContent>','')});
  if(key==='adjacent'||key==='multi')return patch(fixture('conflict'),{[locked]:xml=>key==='multi'?
    xml.replace(' password="ABCD"',''):xml.replace(/<x:sheetProtection[\s\S]*?<\/x:protectedRanges>/,'')});
  if(key==='structure')return patch(fixture('replica'),{
    [other]:xml=>xml.replace('<x:worksheet ','<x:worksheet mc:Ignorable="z" mc:PreserveElements="z:retained" ')
      .replace('</mc:Fallback>','<z:retained field="unselected">do not discard</z:retained></mc:Fallback>')
      .replace('</x:worksheet>','<x:mergeCells count="1"><x:mergeCell ref="A1:B1"/></x:mergeCells><x:dataValidations count="1"><x:dataValidation type="whole" operator="between" sqref="B4"><x:formula1>1</x:formula1><x:formula2>99</x:formula2></x:dataValidation></x:dataValidations></x:worksheet>')});
  if(key==='ignorable'||key==='mandatory')return patch(source(family('transitional')),{[other]:xml=>xml
    .replace('<x:worksheet ','<x:worksheet xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:z="urn:unknown-source" '+(key==='mandatory'?'mc:MustUnderstand="z" ':'mc:Ignorable="z" mc:PreserveAttributes="z:code" '))
    .replace('<x:c r="A4"','<x:c z:code="first &amp; second" r="A4"')});
  if(key==='two'||key==='catalog')return readFileSync(join(process.env.MOKREW_XLSX_EVIDENCE,'incoming',key==='two'?'UI-run-RMT.xlsx':'t71.xlsx'));
  if(key==='validation')return source('s-g066-20261218-075120-K3z82b/tdf104310-2.xlsx');
  if(key==='thread')return source('xlsx-56-notes-and-threaded-review.xlsx');
  if(key==='merge')return source('xlsx-26-metadata-merge-and-split.xlsx');
  if(key==='excelImage')return readFileSync(join(process.env.MOKREW_XLSX_EVIDENCE,'incoming','ExcelImage07.xlsx'));
  if(key==='nativeImage')return source('xlsx-97-native-worksheet-images.xlsx');
  if(key==='signed')return source('xlsx-37-signed-intake-custody.xlsx');
  if(key==='dependent')return patch(fixture('prefix'),{[part]:xml=>xml.replace('</sheetData>',
    '<row r="9"><c r="A9" t="inlineStr"><is><t>aa:bb</t></is></c><c r="B9" t="str"><f>_xlfn.TEXTBEFORE(A9,":",1)</f><v>aa</v></c><c r="C9" t="str"><f>TEXTBEFORE(A9,":",1)</f><v>aa</v></c><c r="D9" t="str"><f>LEFT(A9,2)</f><v>aa</v></c><c r="E9" t="e"><f>_xludf.TEXTBEFORE(A9,":",1)</f><v>#NAME?</v></c><c r="F9" t="e"><f>FOREIGNFN(A9)</f><v>#NAME?</v></c></row></sheetData>')});
  if(key==='foreign')return patch(fixture('structure'),{[other]:xml=>xml.replace('field="unselected"','ref="A1:B6"')});
  if(key==='group')return source('arch07-group-601712a61d8a.xlsx');
  if(key==='mixed')return patch(fixture('group'),{[part]:xml=>xml.replace('$A3+A$1','$A3+G$1').replace('ref="D3:D132"','ref="D3:D66"')
    .replace(/<c r="D([0-9]+)"><f t="shared" si="0"\/>/gu,(all,n)=>+n<67?all:+n===67?
      '<c r="D67"><f t="shared" ref="D67:D132" si="1">A67*2</f>':all.replace('si="0"','si="1"'))});
  if(key==='spill')return source('xlsx-130-already-blocked-dynamic-array.xlsx');
  if(key==='base')return source(common);
  if(key==='graphX')return source('arch07-input-e6df50ec409d.xlsx');
  if(key==='graphU'||key==='graphV')return readFileSync(join(process.env.MOKREW_XLSX_EVIDENCE,'source','R3-'+key.at(-1)+'.xlsx'));
  if(key==='blank'){
    const parts=unzipSync(source('arch07-blank-kinds-8805625f6144.xlsx'));
    parts['xl/sharedStrings.xml']=strToU8('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="3"><si><t></t></si><si><t>unused variant</t></si><si><t>other</t></si></sst>');
    return patch(zipSync(parts),{
      [part]:xml=>xml.replace('<c r="C1" t="inlineStr"><is><t></t></is></c>','<c r="C1" t="s"><v>0</v></c>')
        .replace('</sheetData>','<row r="3"><c r="A3" t="s"><v>2</v></c></row></sheetData>'),
      'xl/_rels/workbook.xml.rels':xml=>xml.replace('</Relationships>','<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml" Id="rReviewStrings"/></Relationships>'),
      '[Content_Types].xml':xml=>xml.replace('</Types>','<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>'),
    });
  }
  if(key==='pages')return source('arch07-row-pages-078d53cfc936.xlsx');
  if(key==='broken')return patch(source(family('transitional')),{[other]:xml=>xml.replace('</x:sheetData>','</x:sheetData><x:autoFilter ref="A4:B6"><x:filterColumn colId="1"><x:dynamicFilter type="M13"/></x:filterColumn></x:autoFilter>')});
  if(key==='prefix'||key==='edge')return readFileSync(join(process.env.MOKREW_XLSX_EVIDENCE,'incoming',key==='prefix'?'Prefix07.xlsx':'Edge07.xlsx'));
  const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
  if(['conflict','replica','double','gated','fallback'].includes(key))return patch(source(family('transitional')),{
    [other]:xml=>xml.replace('<x:worksheet ','<x:worksheet xmlns:mc="'+mc+'" xmlns:z="urn:unavailable" ')
      .replace(/<x:sheetData>[\s\S]*?<\/x:sheetData>/,data=>{
        const choice=(requires,grid)=>'<mc:Choice Requires="'+requires+'">'+grid+'</mc:Choice>';
        const fallback=grid=>'<mc:Fallback>'+grid+'</mc:Fallback>';
        const altered=data.replace('>5<','>91<').replace('>23<','>109<').replace('</x:sheetData>','<x:row r="9"><x:c r="H9"><x:v>118</x:v></x:c></x:row></x:sheetData>');
        const unsupported=choice('x z',altered);
        return '<mc:AlternateContent>'+(
          key==='gated'?unsupported:key==='double'?unsupported+choice('x',data)+fallback('<x:sheetData/>'):
          key==='fallback'?unsupported+fallback(data):choice('x',data)+fallback(key==='replica'?data:altered)
        )+'</mc:AlternateContent>';
      }),
  });
  if(key==='hidden')return patch(source(common),{
    [part]:xml=>xml.replace('r="B1" s="1"','r="B1" s="2"').replace('A1+1','A1+SECRET_HIDE(1)').replace('</sheetData>','</sheetData><sheetProtection sheet="1" objects="1"/>'),
    'xl/styles.xml':xml=>xml.replace('cellXfs count="2"','cellXfs count="3"').replace('</cellXfs>','<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection hidden="1" locked="1"/></xf></cellXfs>'),
  });
  if(key==='protected')return patch(source(common),{
    [part]:xml=>xml.replace('r="B1" s="1"','r="B1" s="2"').replace('r="A1" s="1"','r="A1" s="3"')
      .replace('</sheetData>','</sheetData><sheetProtection sheet="1" objects="1"/>'),
    'xl/styles.xml':xml=>xml.replace('cellXfs count="2"','cellXfs count="4"').replace('</cellXfs>',
      ['hidden="1" locked="1"','locked="0"'].map(flags=>'<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection '+flags+'/></xf>').join('')+'</cellXfs>'),
  });
  if(key==='manual'||key==='manualSave')return patch(source(common),{
    'xl/workbook.xml':xml=>xml.replace('fullCalcOnLoad="1"','calcMode="manual" fullCalcOnLoad="0" calcOnSave="'+Number(key==='manualSave')+'"'),
  });
  const body={
    dynamic:'<row r="1"><c r="A1" t="inlineStr"><is><t>D1</t></is></c><c r="B1"><f>INDIRECT(A1)</f><v>5</v></c><c r="C1"><f>IFERROR(B1+1,77)</f><v>6</v></c><c r="D1"><v>5</v></c></row>',
    implicit:'<row r="1"><c r="B1" t="e"><f>_xlfn.SINGLE(A2:A4)</f><v>#VALUE!</v></c></row><row r="2"><c r="A2"><v>10</v></c><c r="B2"><f>_xlfn.SINGLE(A2:A4)</f><v>10</v></c></row><row r="3"><c r="A3"><v>20</v></c><c r="B3"><f>_xlfn.SINGLE(A2:A4)</f><v>20</v></c></row><row r="4"><c r="A4"><v>30</v></c></row>',
    empty:'',rewire:'<row r="1"><c r="A1"><v>5</v></c><c r="B1"><v>5</v></c><c r="C1"><f>A1+1</f><v>6</v></c></row>',
    noformula:'<row r="1"><c r="A1"><v>417</v></c><c r="B1"><v>418</v></c><c r="C1"><f>_xludf.UNRESOLVED(A1)</f><v>836</v></c></row>',
    spelling:'<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>_xlfn.ERF.PRECISE(A1)</f><v>0.842700792949715</v></c><c r="C1" t="str"><f>_xlfn.FORMULATEXT(B1)</f><v>=_xlfn.ERF.PRECISE(A1)</v></c><c r="D1"><f>LEN(C1)</f><v>22</v></c></row>',
    restricted:'<row r="1"><c r="A1"><v>0</v></c><c r="B1"><f>IF(A1=1,_xlfn.FLOOR.PRECISE(0.3,0.1),-1)</f><v>-1</v></c><c r="C1"><f>IFERROR(B1,77)</f><v>-1</v></c></row>',
    errors:'<row r="1"><c r="A1"><v>0</v></c><c r="B1"><f>IF(A1=1,_xlfn.INTRATE(45000,45100,0,105,2),-1)</f><v>-1</v></c><c r="C1"><f>IFERROR(B1,77)</f><v>-1</v></c></row>',
    tiny:'<row r="1"><c r="A1"><v>0</v></c><c r="B1"><f>IF(A1=1,_xlfn.F.DIST(1E-20,2,2,TRUE),-1)</f><v>-1</v></c><c r="C1"><f>B1&gt;0</f><v>0</v></c></row>',
  }[key];
  if(body===undefined)throw Error(key);
  return patch(source(common),{[part]:xml=>xml.replace(/<sheetData>[\s\S]*?<\/sheetData>/,'<sheetData>'+body+'</sheetData>')});
}
export const cases={
  'XO-01a':'two','XO-01b':'catalog','XO-02':'nativeImage','XO-02b':'excelImage','XO-04':'merge','XO-05':'thread','XO-08':'validation','XQ-05b':'signed',
  'XB-05c':'foreign','XF-01b':'dependent','XF-02':'implicit','XF-06':'base','XF-07':'group','XF-08':'spill',
  'XC-05':'dynamic','XC-06':'base','XB-04b':'adjacent','XB-05b':'structure','XB-06b':'saved','XB-06c':'direct','XB-07b':'multi',
  'XB-10a':'ignorable','XB-10b':'mandatory','XC-01u':'graphU','XC-01v':'graphV','XC-02':'graphX','XC-03':'graphX','XQ-04':'mixed',
  'CM-04b':'protected','XB-01b':'broken','XB-01c':'gated','XB-01d':'pages','XB-02b':'fallback',
  'XB-02c':'gated','XO-11':'protected','CM-02':'prefix','CM-03':'prefix','CM-04':'hidden','CM-05':'manual','CM-06':'base','CM-07':'strict','CM-08':'spelling',
  'XB-01':'empty','XB-02':'double','XB-03a':'strict','XB-03b':'transitional','XB-04':'conflict','XB-05':'replica',
  'XB-06':'transitional','XB-07':'conflict','XB-08':'blank',
  'XF-01':'prefix','XF-03':'spelling','XF-04':'rewire','XF-05':'noformula','XF-09':'restricted','XF-10':'errors',
  'XF-11':'tiny','XF-12':'prefix','XC-04a':'manual','XC-04b':'manualSave','XQ-01':'base','XQ-02':'base','XQ-05':'base',
};
export const outputName=tag=>'07-'+tag+'.xlsx';
export function fixtures(tags){
  return tags.map(tag=>({name:outputName(tag),create:path=>writeFileSync(path,fixture(cases[tag]))}));
}
