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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import {randomUUID} from 'node:crypto';
import type {DocumentEngine,DocumentFields,OpenDocument} from '@mokrew/contracts/document-engine';
import {record,string} from '@mokrew/contracts/schema';

// Keep the new book out of the workspace until the complete worksheet batch
// has both compiled and reopened. Only the service can supply transfer parts.
export async function compileWorksheetOutput(engine:DocumentEngine,blank:Uint8Array,imports:DocumentFields[],signal:AbortSignal) {
  const names=imports.map(item=>string(item.name,'目标工作表名'));
  const used=new Set(names.map(name=>name.toLowerCase()));
  if(used.size!==names.length)throw new Error('输出工作表名称重复。');
  let temporary='_Blank';
  for(let n=2;used.has(temporary.toLowerCase());n++)temporary='_Blank'+n;
  const document=(bytes:Uint8Array):OpenDocument=>({id:randomUUID(),name:'Output.xlsx',bytes,history:[],cursor:0,cleanCursor:0});
  const tabs=async(id:string)=>{
    const model=record(await engine.project(id,{view:'workbench'},signal));
    const sheets=record(model.workbook).sheets;
    if(!isList(sheets))throw new Error('无法读取输出工作表。');
    return sheets.map(sheet=>record(sheet));
  };
  const output=document(blank);
  await engine.open(output);
  try{
    const sheetId=string((await tabs(output.id))[0]?.id,'初始表');
    if(record(itemAt(imports, 0).transfer).namespace==='http://purl.oclc.org/ooxml/spreadsheetml/main')
      engine.apply(output.id,{kind:'document.setConformance',conformance:'strict'});
    signal.throwIfAborted();
    engine.apply(output.id,{kind:'document.batch',commands:[
      {kind:'workbook.renameSheet',sheetId,name:temporary},
      ...imports,
      {kind:'workbook.deleteSheet',sheetId},
    ]});
    const bytes=await engine.serialize(output.id,false);
    const copy=document(bytes);
    await engine.open(copy);
    try{
      const reopened=await tabs(copy.id);
      if(reopened.length!==names.length||names.some((name,i)=>reopened[i]?.name!==name))
        throw new Error('重开后工作表名称或顺序不一致，未写入文件。');
    }finally{engine.close(copy.id)}
    return {bytes,names};
  }finally{engine.close(output.id)}
}
