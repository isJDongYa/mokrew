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
import {basename,extname,join} from 'node:path';
import type { DocumentFiles } from './storage/index.js';

// Plan names before writing anything. Never replace a file created by another
// writer, or remove a file someone else modified during an interrupted export.
export function saveNewWordFiles(files:DocumentFiles, folder:string, outputs:{name:string;bytes:Buffer}[],
  authorize:(path:string)=>string, verify:()=>void) {
  verify();
  if(!files.statSync(folder).isDirectory())throw new Error('请选择输出目录。');
  const destinations=new Set<string>();
  const plan:{path:string;bytes:Buffer}[]=[];
  for(const {name,bytes} of outputs){
    const ext=extname(name);
    if(!name || name!==basename(name) || /[\\/:\x00-\x1f\x7f]/u.test(name) || !ext)
      throw new Error('无效的导出文件名。');
    let index=1;
    for(;;){
      const next=index===1?name:name.slice(0,-ext.length)+'-'+index+ext;
      const path=authorize(join(folder,next));
      const key=path.normalize('NFC').toLowerCase();
      if(!destinations.has(key)&&!files.existsSync(path)){
        destinations.add(key);plan.push({path,bytes});break;
      }
      ++index;
    }
  }
  verify();
  const created:typeof plan=[];
  try{
    for(const item of plan){
      verify();
      if(authorize(item.path)!==item.path)throw new Error('输出目录已变更，请重新选择。');
      files.atomicWriteNew(item.path,item.bytes);
      created.push(item);
    }
  }catch(error){
    for(const item of created.reverse())try{
      if(item.bytes.equals(files.readFileSync(item.path)))files.unlinkSync(item.path);
    }catch{}
    throw error;
  }
  return {paths:plan.map(item=>item.path)};
}
