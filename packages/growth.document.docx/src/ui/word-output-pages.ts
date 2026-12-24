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
import { records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { WordOutputRange, WordOutputSource } from './word-document-output.js';
import { wordFieldPagination } from './word/render/word-field-pagination.js';

type Boundary={id:string;offset?:number};
type Identity=Pick<WordOutputSource,'path'|'name'|'version'|'revision'>;

// Keep a pagination snapshot for each selected revision. A repeated header row
// appears on several pages but only its first instance owns a source range.
export function wordOutputPages(){
  const cuts=new WeakMap<WordOutputSource,Map<number,Boundary>>();
  function measure(identity:Identity,word:Fields,papers:HTMLElement[]):WordOutputSource{
    const {count,paragraphs,fragments}=wordFieldPagination(papers,records(word.sections));
    const starts=new Map<number,Boundary>();
    const source:WordOutputSource={...identity,pages:count,headings:[]};
    function walk(blocks:Fields[],body:boolean){
      for(const block of blocks){
        if(block.type==='table'){
          for(const row of records(block.rows))for(const cell of records(row.cells))walk(records(cell.blocks),false);
          continue;
        }
        const id=stringValue(block.id),page=paragraphs[id]?.physical;
        if(!page)continue;
        if(!starts.has(page))starts.set(page,{id});
        for(const part of fragments[id]??[])if(part.start>0&&!starts.has(part.physical))
          starts.set(part.physical,{id,offset:part.start});
        if(body && typeof block.outlineLevel==='number' && block.outlineLevel>=0 && block.outlineLevel<9 && !block.parentContentControlId)
          source.headings.push({id,level:block.outlineLevel+1,text:stringValue(block.text),page});
      }
    }
    walk(records(word.blocks),true);
    cuts.set(source,starts);
    return source;
  }

  function input({source,start,end,first,stopBefore}:WordOutputRange){
    const {path,version,revision,pages,name}=source;
    const boundary=(page:number)=>{
      const point=cuts.get(source)?.get(page);
      if(!point)throw new Error(name+' 第 '+page+' 页无法定位到正文，请调整范围。');
      return point;
    };
    return {path,version,revision,range:{
      first:first?{id:first}:start===1?undefined:boundary(start),
      stopBefore:stopBefore?{id:stopBefore}:end===pages?undefined:boundary(end+1),
    }};
  }
  return {measure,input};
}
