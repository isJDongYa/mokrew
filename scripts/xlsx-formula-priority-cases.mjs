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
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

// Local External observations on fixture 04. H131:H155 were added only after the C5 edit.
// [cell, OOXML formula, cache type, original cache, result with C5=20, formula attributes]
export const samples=[
  ["H4","SUMIF(D4:D7,\"Pending\",C4:C7)","n","35.8","38.2"],
  ["J4","_xlfn._xlws.FILTER(C4:C7,D4:D7=\"Pending\")","n","17.6","20",{"t":"array","ref":"J4:J5"}],
  ["K4","_xlfn.UNIQUE(D4:D7)","str","Reviewed","Reviewed",{"t":"array","ref":"K4:K5"}],
  ["L4","_xlfn._xlws.SORT(C4:C7,1,-1)","n","18.8","20",{"t":"array","ref":"L4:L7"}],
  ["M4","_xlfn.SEQUENCE(3,1)","n","1","1",{"t":"array","ref":"M4:M6"}],
  ["N4","_xlfn.TAKE(C4:C7,2)","n","17","17",{"t":"array","ref":"N4:N5"}],
  ["O4","_xlfn.VSTACK(C4,C5)","n","17","17",{"t":"array","ref":"O4:O5"}],
  ["P4","_xlfn.TEXTSPLIT(\"East-007\",\"-\")","str","East","East",{"t":"array","ref":"P4:Q4"}],
  ["Q4",null,"str","007","007"],
  ["H5","_xlfn.MAXIFS(C4:C7,D4:D7,\"Pending\")","n","18.2","20"],
  ["J5",null,"n","18.2","18.2"],
  ["K5",null,"str","Pending","Pending"],
  ["L5",null,"n","18.2","18.8"],
  ["M5",null,"n","2","2"],
  ["N5",null,"n","17.6","20"],
  ["O5",null,"n","17.6","20"],
  ["H6","_xlfn.MINIFS(C4:C7,D4:D7,\"Pending\")","n","17.6","18.2"],
  ["L6",null,"n","17.6","18.2"],
  ["M6",null,"n","3","3"],
  ["H7","SUMIFS(C4:C7,D4:D7,\"Pending\",C4:C7,\">17.7\")","n","18.2","38.2"],
  ["L7",null,"n","17","17"],
  ["H8","AVERAGEIF(D4:D7,\"Pending\",C4:C7)","n","17.9","19.1"],
  ["H9","COUNTIFS(D4:D7,\"P*\",C4:C7,\">=17\")","n","2","2"],
  ["H10","_xlfn.AGGREGATE(9,6,C4:C7)","n","71.6","74"],
  ["J10","SUM(_xlfn.ANCHORARRAY(J4))","n","35.8","38.2",{"t":"shared","ref":"J10:O10","si":"0"}],
  ["K10","ROWS(_xlfn.ANCHORARRAY(K4))","n","2","2"],
  ["L10",null,"n","71.6","74",{"t":"shared","si":"0"}],
  ["M10",null,"n","6","6",{"t":"shared","si":"0"}],
  ["N10",null,"n","34.6","37",{"t":"shared","si":"0"}],
  ["O10",null,"n","34.6","37",{"t":"shared","si":"0"}],
  ["P10","COLUMNS(_xlfn.ANCHORARRAY(P4))","n","2","2"],
  ["H11","SUBTOTAL(109,C4:C7)","n","71.6","74"],
  ["H12","_xlfn.XLOOKUP(\"Pending\",D4:D7,C4:C7,\"missing\",0,-1)","n","18.2","18.2"],
  ["H13","_xlfn.XMATCH(\"Pending\",D4:D7,0,-1)","n","3","3"],
  ["H14","VLOOKUP(A5,A4:C7,3,FALSE)","n","17.6","20"],
  ["H15","INDEX(C4:C7,MATCH(\"Pending\",D4:D7,0))","n","17.6","20",{"t":"array","ref":"H15"}],
  ["H16","_xlfn.ISFORMULA(H4)","b","1","1"],
  ["H17","_xlfn.FORMULATEXT(H4)","str","=SUMIF(D4:D7,\"Pending\",C4:C7)","=SUMIF(D4:D7,\"Pending\",C4:C7)"],
  ["H18","_xlfn.SHEET(C4)","n","1","1",{"ca":"1"}],
  ["H19","_xlfn.SHEETS()","n","1","1",{"ca":"1"}],
  ["H20","_xlfn.XOR(TRUE,FALSE)","b","1","1"],
  ["H21","IFERROR(1/0,\"err\")","str","err","err"],
  ["H22","_xlfn.IFNA(NA(),123)","n","123","123"],
  ["H23","IF(FALSE,1/0,42)","n","42","42"],
  ["H24","IF(1,,9)","n","0","0"],
  ["H25","_xlfn.LET(_xlpm.x,C5,_xlpm.x*2)","n","35.2","40"],
  ["H26","_xlfn.SWITCH(D5,\"Pending\",1,0)","n","1","1",{"t":"array","ref":"H26"}],
  ["H27","_xlfn.IFS(C5>19,\"A\",TRUE,\"B\")","str","B","A",{"t":"array","ref":"H27"}],
  ["H28","H5+1","n","19.2","21"],
  ["H29","IFERROR(H5,0)","n","18.2","20"],
  ["H30","SUM(H5:H6)","n","35.8","38.2"],
  ["H31","ISERROR(H5)","b","0","0"],
  ["H32","_xlfn.TEXTBEFORE(\"East-007\",\"-\")","str","East","East"],
  ["H33","_xlfn.TEXTAFTER(\"East-007\",\"-\")","str","007","007"],
  ["H34","INDEX(_xlfn.TEXTSPLIT(\"East-007\",\"-\"),1,2)","str","007","007"],
  ["H35","_xlfn.TEXTJOIN(\"-\",TRUE,D4:D5)","str","Reviewed-Pending","Reviewed-Pending"],
  ["H36","_xlfn.NUMBERVALUE(\"1.234,56\",\",\",\".\")","n","1234.56","1234.56"],
  ["H37","_xlfn.UNICHAR(20013)","str","中","中"],
  ["H38","_xlfn.UNICODE(\"中\")","n","20013","20013"],
  ["H39","LENB(\"中A\")","n","3","3"],
  ["H40","LEFTB(\"中A\",2)","str","中","中"],
  ["H41","TEXT(12.3,\"000.00\")","str","012.30","012.30"],
  ["H42","TEXT(DATE(2024,2,29),\"yyyy-mm-dd\")","str","2024-02-29","2024-02-29"],
  ["H43","DATEDIF(DATE(2020,2,29),DATE(2024,2,28),\"y\")","n","3","3"],
  ["H44","_xlfn.WORKDAY.INTL(DATE(2024,3,1),1,1)-DATE(2024,3,1)","n","3","3"],
  ["H45","EOMONTH(DATE(2024,2,1),0)-DATE(2024,2,1)","n","28","28"],
  ["H46","ROUND(2.675,2)","n","2.68","2.68"],
  ["H47","ROUND(-1.005,2)","n","-1.01","-1.01"],
  ["H48","0.1+0.2=0.3","b","1","1"],
  ["H49","SUMPRODUCT((D4:D7=\"Pending\")*C4:C7)","n","35.8","38.2",{"t":"array","ref":"H49"}],
  ["H50","SUMIF(D4:D7,\"p*\",C4:C7)","n","35.8","38.2"],
  ["H51","COUNTIF(D4:D7,\"<>Reviewed\")","n","2","2"],
  ["H52","SUM(INDIRECT(\"C4:C7\"))","n","71.6","74",{"ca":"1"}],
  ["H53","SUM(OFFSET(C4,1,0,2,1))","n","35.8","38.2",{"ca":"1"}],
  ["H54","SUM(ReviewRecords[Reading])","n","397.8","400.2"],
  ["H55","SUM(_xlfn._xlws.FILTER(C4:C7,D4:D7=\"Pending\"))","n","35.8","38.2",{"t":"array","ref":"H55"}],
  ["H56","INDEX(_xlfn._xlws.SORT(C4:C7,1,-1),1)","n","18.8","20",{"t":"array","ref":"H56"}],
  ["H57","ROWS(_xlfn.UNIQUE(D4:D7))","n","2","2",{"t":"array","ref":"H57"}],
  ["H58","SUM(_xlfn.SEQUENCE(3,2))","n","21","21"],
  ["H59","INDEX(_xlfn.SORTBY(C4:C7,C4:C7,-1),1)","n","18.8","20",{"t":"array","ref":"H59"}],
  ["H60","SUM(_xlfn.TAKE(C4:C7,2))","n","34.6","37"],
  ["H61","SUM(_xlfn.DROP(C4:C7,2))","n","37","37"],
  ["H62","SUM(_xlfn.CHOOSECOLS(C4:D7,1))","n","71.6","74"],
  ["H63","SUM(_xlfn.CHOOSEROWS(C4:C7,1,3))","n","35.2","35.2"],
  ["H64","SUM(_xlfn.VSTACK(C4,C5))","n","34.6","37"],
  ["H65","SUM(_xlfn.HSTACK(C4,C5))","n","34.6","37"],
  ["H66","SUM(_xlfn.TOCOL(C4:C7))","n","71.6","74"],
  ["H67","SUM(_xlfn.TOROW(C4:C7))","n","71.6","74"],
  ["H68","SUM(_xlfn.WRAPROWS(C4:C7,2))","n","71.6","74",{"t":"array","ref":"H68"}],
  ["H69","SUM(_xlfn.WRAPCOLS(C4:C7,2))","n","71.6","74",{"t":"array","ref":"H69"}],
  ["H70","SUM(_xlfn.EXPAND(C4:C5,4,1,0))","n","34.6","37",{"t":"array","ref":"H70"}],
  ["H71","_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)(C5)","n","35.2","40",{"t":"array","ref":"H71"}],
  ["H72","SUM(_xlfn.MAP(C4:C7,_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)))","n","143.2","148",{"t":"array","ref":"H72"}],
  ["H73","SUM(_xlfn.BYROW(C4:C7,_xlfn.LAMBDA(_xlpm.x,SUM(_xlpm.x))))","n","71.6","74"],
  ["H74","SUM(_xlfn.BYCOL(C4:C7,_xlfn.LAMBDA(_xlpm.x,SUM(_xlpm.x))))","n","71.6","74"],
  ["H75","_xlfn.REDUCE(0,C4:C7,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b))","n","71.6","74",{"t":"array","ref":"H75"}],
  ["H76","SUM(_xlfn.SCAN(0,C4:C7,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b)))","n","176","183.2",{"t":"array","ref":"H76"}],
  ["H77","SUM(_xlfn.MAKEARRAY(2,2,_xlfn.LAMBDA(_xlpm.i,_xlpm.j,_xlpm.i+_xlpm.j)))","n","12","12",{"t":"array","ref":"H77"}],
  ["H78","_xlfn.LAMBDA(_xlpm.x,_xlfn.ISOMITTED(_xlpm.x))()","e","#VALUE!","#VALUE!",{"t":"array","ref":"H78"}],
  ["H79","SUM(MUNIT(2))","e","#NAME?","#NAME?"],
  ["H80","SUM(_xlfn.RANDARRAY(1,1,5,5,TRUE))","n","5","5",{"ca":"1"}],
  ["H81","_xlfn.CEILING.MATH(-2.3)","n","-2","-2"],
  ["H82","FLOOR.MATH(-2.3)","e","#NAME?","#NAME?",{"t":"array","ref":"H82"}],
  ["H83","CEILING.PRECISE(-2.3)","e","#NAME?","#NAME?",{"t":"array","ref":"H83"}],
  ["H84","FLOOR.PRECISE(-2.3)","e","#NAME?","#NAME?",{"t":"array","ref":"H84"}],
  ["H85","_xlfn.BASE(31,16)","str","1F","1F"],
  ["H86","_xlfn.DECIMAL(\"1F\",16)","n","31","31"],
  ["H87","_xlfn.ARABIC(\"XIV\")","n","14","14"],
  ["H88","_xlfn.BITAND(6,3)","n","2","2"],
  ["H89","_xlfn.BITOR(6,3)","n","7","7"],
  ["H90","_xlfn.BITXOR(6,3)","n","5","5"],
  ["H91","_xlfn.BITLSHIFT(3,2)","n","12","12"],
  ["H92","_xlfn.BITRSHIFT(8,2)","n","2","2"],
  ["H93","_xlfn.ACOT(1)","n","0.785398163397448","0.785398163397448"],
  ["H94","_xlfn.ACOTH(2)","n","0.549306144334055","0.549306144334055"],
  ["H95","_xlfn.COT(1)","n","0.642092615934331","0.642092615934331"],
  ["H96","_xlfn.COTH(1)","n","1.31303528549933","1.31303528549933"],
  ["H97","_xlfn.CSC(1)","n","1.18839510577812","1.18839510577812"],
  ["H98","_xlfn.CSCH(1)","n","0.850918128239322","0.850918128239322"],
  ["H99","_xlfn.SEC(1)","n","1.85081571768093","1.85081571768093"],
  ["H100","_xlfn.SECH(1)","n","0.648054273663885","0.648054273663885"],
  ["H101","GAMMA(5)","e","#NAME?","#NAME?",{"t":"array","ref":"H101"}],
  ["H102","GAUSS(1)","e","#NAME?","#NAME?",{"t":"array","ref":"H102"}],
  ["H103","PHI(0)","e","#NAME?","#NAME?",{"t":"array","ref":"H103"}],
  ["H104","COMBINA(4,2)","e","#NAME?","#NAME?",{"t":"array","ref":"H104"}],
  ["H105","PERMUTATIONA(3,2)","e","#NAME?","#NAME?",{"t":"array","ref":"H105"}],
  ["H106","_xlfn.BINOM.DIST.RANGE(4,0.5,2,3)","n","0.625","0.625"],
  ["H107","CONFIDENCE.T(0.05,1,10)","e","#NAME?","#NAME?",{"t":"array","ref":"H107"}],
  ["H108","SUM(_xlfn.MODE.MULT(1,1,2,2,3))","n","3","3"],
  ["H109","_xlfn.IMCOSH(\"1+i\")","str","0.833730025131149+0.988897705762865i","0.833730025131149+0.988897705762865i"],
  ["H110","_xlfn.IMCOT(\"1+i\")","str","0.217621561854403-0.868014142895925i","0.217621561854403-0.868014142895925i"],
  ["H111","_xlfn.IMCSC(\"1+i\")","str","0.621518017170429-0.303931001628426i","0.621518017170429-0.303931001628426i"],
  ["H112","_xlfn.IMCSCH(\"1+i\")","str","0.303931001628426-0.621518017170429i","0.303931001628426-0.621518017170429i"],
  ["H113","_xlfn.IMSEC(\"1+i\")","str","0.498337030555187+0.591083841721045i","0.498337030555187+0.591083841721045i"],
  ["H114","_xlfn.IMSECH(\"1+i\")","str","0.498337030555187-0.591083841721045i","0.498337030555187-0.591083841721045i"],
  ["H115","_xlfn.IMSINH(\"1+i\")","str","0.634963914784736+1.29845758141598i","0.634963914784736+1.29845758141598i"],
  ["H116","_xlfn.IMTAN(\"1+i\")","str","0.271752585319512+1.08392332733869i","0.271752585319512+1.08392332733869i"],
  ["H117","FORECAST.ETS(9,C4:C7,{1;2;3;4},0)","e","#NAME?","#NAME?",{"t":"array","ref":"H117"}],
  ["H118","FORECAST.ETS.CONFINT(9,C4:C7,{1;2;3;4},0.95,0)","e","#NAME?","#NAME?",{"t":"array","ref":"H118"}],
  ["H119","FORECAST.ETS.SEASONALITY(C4:C7,{1;2;3;4})","e","#NAME?","#NAME?",{"t":"array","ref":"H119"}],
  ["H120","FORECAST.ETS.STAT(C4:C7,{1;2;3;4},1,0)","e","#NAME?","#NAME?",{"t":"array","ref":"H120"}],
  ["H121","FILTERXML(\"<r><i>abc</i></r>\",\"//i\")","e","#NAME?","#NAME?",{"t":"array","ref":"H121"}],
  ["H122","ROUND(1.005,2)","n","1.01","1.01"],
  ["H123","TEXT(1234.567,\"#,##0.00\")","str","1,234.57","1,234.57"],
  ["H124","COUNTIF(D4:D7,\"pending\")","n","2","2"],
  ["H125","SUM(C4:C7)","n","71.6","74"],
  ["H126","AVERAGE(C4:C7)","n","17.9","18.5"],
  ["H127","COUNTIF(D4:D7,\"Pending\")","n","2","2"],
  ["H128","IF(C4>16,\"OK\",\"NO\")","str","OK","OK"],
  ["H129","_xlfn.XLOOKUP(A5,A4:A7,C4:C7)","n","17.6","20"],
  ["H130","SUMPRODUCT(C4:C7,C4:C7)","n","1283.44","1373.68",{"t":"array","ref":"H130"}],
  ["H131","DOLLAR(1234.56,2)","str","￥1,234.56","￥1,234.56"],
  ["H132","NUMBERSTRING(1234,2)","str","壹仟贰佰叁拾肆","壹仟贰佰叁拾肆"],
  ["H133","_wpsfn.ROUNDBANK(2.5,0)","n","2","2"],
  ["H134","_wpsfn.ROUNDBANK(3.5,0)","n","4","4"],
  ["H135","_wpsfn.REGEXP(\"AB123\",\"[0-9]+\")","str","123","123",{"t":"array","ref":"H135"}],
  ["H136","_xlfn.ARRAYTOTEXT(C4:C7)","str","17, 20, 18.2, 18.8","17, 20, 18.2, 18.8"],
  ["H137","_xlfn.VALUETOTEXT(C5)","str","20","20"],
  ["H138","_xlfn.PERCENTOF(C4,C4:C7)","n","0.22972972972973","0.22972972972973"],
  ["H139","ROWS(_xlfn.GROUPBY(D4:D7,C4:C7,_xleta.SUM,0,0))","n","2","2"],
  ["H140","ROWS(_xlfn.PIVOTBY(D4:D7,D4:D7,C4:C7,_xleta.SUM,0,0))","n","3","3"],
  ["H141","ROWS(_xlfn.TRIMRANGE(C4:C23))","n","18","18"],
  ["H142","_wpsfn.SUBSTITUTES(\"a-b-c\",\"-\",\"/\")","str","a/b/c","a/b/c"],
  ["H143","ROWS(_wpsfn.REPTARRAY(C4:C5,2))","n","4","4"],
  ["H144","_wpsfn.SHEETSNAME(1)","e","#VALUE!","#VALUE!",{"ca":"1","t":"array","ref":"H144"}],
  ["H145","ASC(\"ＡＢ１２\")","str","AB12","AB12"],
  ["H146","DBCS(\"AB12\")","str","ＡＢ１２","ＡＢ１２"],
  ["H147","IFERROR(1/0,0)","n","0","0"],
  ["H148","DATE(1900,3,1)-DATE(1900,2,28)","n","2","2"],
  ["H149","TEXT(0.126,\"0.0%\")","str","12.6%","12.6%"],
  ["H150","DATEDIF(DATE(2024,1,31),DATE(2024,2,29),\"m\")","n","0","0"],
  ["H151","LEN(\"甲乙A\")","n","3","3"],
  ["H152","SUMIF(D4:D7,\"P?nding\",C4:C7)","n","38.2","38.2"],
  ["H153","_xlfn.XLOOKUP(\"notthere\",D4:D7,C4:C7,\"missing\")","str","missing","missing"],
  ["H154","COUNTBLANK(I4:I7)","n","4","4"],
  ["H155","SUM(C4:C7)-SUM(H5:H6)","n","35.8","35.8"],
];

const escape=value=>value.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
export const path='xl/worksheets/sheet1.xml';
export function withFormulas(original,rows) {
  const zip=unzipSync(original);
  const additions=new Map();
  const dynamic=rows.filter(([cell,,,,,attrs])=>attrs?.t==='array' && !/^H/u.test(cell));
  if (dynamic.length) {
    const append=(name,tag,node)=>{ zip[name]=strToU8(strFromU8(zip[name]).replace('</'+tag+'>',node+'</'+tag+'>')) };
    append('[Content_Types].xml','Types','<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>');
    append('xl/_rels/workbook.xml.rels','Relationships','<Relationship Id="rFx" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>');
    zip['xl/metadata.xml']=strToU8('<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'+
      '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" cellMeta="1"/></metadataTypes>'+
      '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'+
      '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>');
  }
  for (const [cell,formula,type,value,,attrs] of rows) {
    const row=Number(cell.slice(1));
    const attributes=Object.entries(attrs??{}).map(([key,v])=>' '+key+'="'+v+'"').join('');
    const f=formula===null && !attrs?'':formula===null?'<x:f'+attributes+'/>':'<x:f'+attributes+'>'+escape(formula)+'</x:f>';
    const v=value==null?'':'<x:v>'+escape(String(value))+'</x:v>';
    additions.set(row,(additions.get(row)??'')+'<x:c r="'+cell+'" t="'+type+'"'+(dynamic.some(([ref])=>ref===cell)?' cm="1"':'')+'>'+f+v+'</x:c>');
  }
  const xml=strFromU8(zip[path]).replace(/<x:row r="(\d+)"[^>]*>[\s\S]*?<\/x:row>/gu,(xml,r)=>{
    const data=additions.get(+r);
    additions.delete(+r);
    return data ? xml.replace('</x:row>',data+'</x:row>') : xml;
  });
  const more=[...additions].sort(([a],[b])=>a-b).map(([r,cells])=>'<x:row r="'+r+'">'+cells+'</x:row>').join('');
  zip[path]=strToU8(xml.replace('</x:sheetData>',more+'</x:sheetData>'));
  return zipSync(zip);
}
