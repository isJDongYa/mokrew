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
import {strFromU8,strToU8} from 'fflate';
export const fixtures=['docx-19-operating-procedures-numbering.docx'];
const key=n=>'197A'+String(n).padStart(4,'0');
export const id=n=>'word:para:'+key(n);

function level(index,format,pattern,start,other='',extra=''){
  const stop=(index+2)*600;
  return '<w:lvl w:ilvl="'+index+'"><w:start w:val="'+start+'"/><w:numFmt w:val="'+format+'"'+extra+'/>'+other+
    '<w:suff w:val="tab"/><w:lvlText w:val="'+pattern+'"/><w:lvlJc w:val="left"/>'+
    '<w:pPr><w:tabs><w:tab w:val="num" w:pos="'+stop+'"/></w:tabs><w:ind w:left="'+stop+'" w:hanging="960"/></w:pPr>'+
    '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:color w:val="245779"/></w:rPr></w:lvl>';
}

const p=(n,text,list,index=0,other='')=>'<w:p w14:paraId="'+key(n)+'"><w:pPr>'+
  (list?'<w:numPr><w:ilvl w:val="'+index+'"/><w:numId w:val="'+list+'"/></w:numPr>':'')+
  '<w:spacing w:before="0" w:after="120"/>'+other+'</w:pPr><w:r><w:t>'+text+'</w:t></w:r></w:p>';

export function listLevels(xml,parts,standard=false){
  const first=standard?level(0,'upperRoman','%1.',4,'',' w:format="a"'):level(0,'custom','%1.',4,'',' w:format="I"');
  const levels=first+level(1,'upperLetter','%1.%2)',28)+level(2,'lowerRoman','%1.%2.%3.',6,'<w:isLgl/>')+
    level(3,'lowerRoman','%4)',6)+level(4,'custom','%5.',3,'',' w:format="unknownSequence"');
  const ref='word/numbering.xml';
  const base='<w:abstractNum w:abstractNumId="301"><w:multiLevelType w:val="multilevel"/>'+levels+'</w:abstractNum>';
  const instance=(n,extra='')=>'<w:num w:numId="'+n+'"><w:abstractNumId w:val="301"/>'+extra+'</w:num>';
  const override=(n,level)=>'<w:lvlOverride w:ilvl="'+n+'">'+level+'</w:lvlOverride>';
  const local=standard?level(1,'chineseCountingThousand','%2、',101):
    level(1,'custom','%2、',101,'',' w:format="一, 十, 一○○(简), ..."');
  const instances=instance(301)+instance(302,override(0,'<w:startOverride w:val="9"/>')+override(1,local))+
    instance(303,override(0,level(0,'custom','%1.',6,'',' w:format="Α, Β, Γ, ..."')));
  parts[ref]=strToU8(strFromU8(parts[ref]).replace('<w:num w:numId="1">',base+'$&').replace('</w:numbering>',instances+'$&'));
  const body=p(1,'Harbor inspection register')+p(2,'Intake chamber',301,0,'<w:outlineLvl w:val="0"/>')+
    p(3,'Check relief vents',301,1,'<w:ind w:left="2100"/>')+p(4,'Follow the safety order',301,2)+
    p(5,'Lower valve',301,3)+p(6,'Service route',302)+p(7,'Branch pressure',302,1)+
    p(8,'Return pressure',302,1)+p(9,'Gauge reading',303)+p(10,'Spare route',301,4)+
    p(11,'Reserve power',301)+p(12,'Standby power',301)+p(13,'Emergency isolator',204);
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'<w:sectPr/></w:body>');
}
