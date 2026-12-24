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
import { isObject } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
import { dirname, isAbsolute, posix, relative, sep } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

type WorkbookLinks = {
  workbook:{externalReferences?:readonly {partPath:string;pathRelationshipId?:string;externalTarget?:string}[]};
  worksheets:ReadonlyMap<string,{partPath:string;hyperlinks?:readonly {relationshipId?:string;target?:string}[]}>;
};
export type RelativeBinding=Readonly<{
  source:string;part:string;id:string;original:string;target:string;
}>;

function portableLink(target:string,before:string,after:string) {
  if (!target || /^(?:[a-z][a-z\d+.\-]*:|[/\\#?])/iu.test(target)) return;
  const original=new URL(target.replaceAll('\\','/'),pathToFileURL(before));
  const logical=fileURLToPath(original);
  const local=relative(dirname(after),logical);
  if (isAbsolute(local)) throw new Error('跨卷的相对链接无法保留，请改用同卷位置');
  const suffix=original.search+original.hash;
  const body=local.split(sep).map(encodeURIComponent).join('/')||'.';
  const candidate=body+(original.pathname.endsWith('/')?'/':'')+suffix;
  const check=new URL(candidate,pathToFileURL(after));
  if (fileURLToPath(check)!==logical || check.search!==original.search || check.hash!==original.hash)
    throw new Error('另存位置无法解析到原有链接');
  return candidate;
}

// Use the live worksheet and workbook bindings, including edits that have
// not yet allocated a physical .rels member. Resolution is lexical only.
export function workbookRelocation(ast:WorkbookLinks,before:string|undefined,after:string) {
  const changes=new Map<string,RelativeBinding>();
  if (!before || dirname(before)===dirname(after)) return [];
  const previous=before;
  function bind(source:string,id?:string,target?:string) {
    if(!target || !id) return;
    const next=portableLink(target,previous,after);
    if(!next || next===target) return;
    const part=posix.join(posix.dirname(source),'_rels',posix.basename(source)+'.rels');
    const key=JSON.stringify([part,id]);
    if (changes.has(key) && changes.get(key)?.original!==target) throw new Error('工作簿的链接目标不一致');
    changes.set(key,Object.freeze({source,part,id,original:target,target:next}));
  }
  for(const sheet of ast.worksheets.values())
    for(const link of sheet.hyperlinks??[])bind(sheet.partPath,link.relationshipId,link.target);
  for(const book of ast.workbook.externalReferences??[])
    bind(book.partPath,book.pathRelationshipId,book.externalTarget);
  return Object.freeze([...changes.values()]);
}

// Undo and redo are reconstructed by replaying the authoring journal over
// the initial workbook. Rebase only the structured link operands in that log.
type Edit=Record<string,unknown>;
export function relocatedCommands(history:readonly Edit[],before:string,after:string):readonly Edit[] {
  let changed=false;
  const mapped=history.map(entry=>{
    if(entry.kind==='document.batch' && isList(entry.commands) && entry.commands.every(isObject)) {
      const commands=relocatedCommands(entry.commands,before,after);
      if(commands!==entry.commands) {
        changed=true;
        return {...entry,commands};
      }
    }
    if(entry.kind==='sheet.setHyperlink' && typeof entry.target==='string') {
      const target=portableLink(entry.target,before,after);
      if(target && target!==entry.target) {
        changed=true;
        return {...entry,target};
      }
    }
    return entry;
  });
  return changed?mapped:history;
}
