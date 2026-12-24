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
export const files=['docx-73-south-reach-cell-border-priorities.docx'];
const stroke=(side,color,style='single',size=12)=>'<w:'+side+' w:val="'+style+'"'+(color?' w:sz="'+size+'" w:color="'+color+'"':'')+'/>';
const sides=edges=>'<w:tcBorders>'+edges+'</w:tcBorders>';
const condition=(name,edges)=>'<w:tblStylePr w:type="'+name+'"><w:tcPr>'+sides(edges)+'</w:tcPr></w:tblStylePr>';
export function borderSample(spaced){
  return (xml,parts)=>{
    const styles='word/styles.xml';
    const custom='<w:style w:type="table" w:styleId="LevelBorders"><w:name w:val="Level borders"/><w:basedOn w:val="TableGrid"/>'+
      condition('firstRow',stroke('top','733480')+stroke('bottom','234ED1','double',16))+
      condition('band1Horz',stroke('left','137340'))+condition('band2Horz',stroke('bottom','843C1D'))+'</w:style>';
    parts[styles]=strToU8(strFromU8(parts[styles]).replace('</w:styles>',custom+'</w:styles>'));
    return xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/u,original=>{
      const base='<w:tblBorders>'+['top','left','bottom','right','insideH','insideV'].map(s=>stroke(s,'778899','single',8)).join('')+'</w:tblBorders>';
      const exception='<w:tblPrEx><w:tblBorders>'+stroke('left','D08F21')+stroke('insideH','B62344')+stroke('insideV','A34C0D')+'</w:tblBorders></w:tblPrEx>';
      const direct=[
        [stroke('top',null,'none')+stroke('bottom',null,'nil'),'',stroke('top','025ECE')],
        [stroke('top','BF4444','single',8),stroke('right',null,'nil'),stroke('top',null,'none')],
        ['',stroke('bottom',null,'none'),stroke('left','CF2341','single',16)],
      ];
      let r=0;
      return original.replace('w:val="TableGrid"','w:val="LevelBorders"')
        .replace('<w:tblLayout',(spaced?'<w:tblCellSpacing w:type="dxa" w:w="100"/>':'')+base+'<w:tblLayout')
        .replace(/<w:tr>[\s\S]*?<\/w:tr>/gu,row=>{
          const index=r++;let c=0;
          return row.replace('<w:tr>','<w:tr>'+(index===2?exception:''))
            .replace(/<w:tcBorders>[\s\S]*?<\/w:tcBorders>/gu,'')
            .replace(/<\/w:tcPr>/gu,()=>{const edge=direct[index][c++];return (edge?sides(edge):'')+'</w:tcPr>'});
        });
    });
  };
}
