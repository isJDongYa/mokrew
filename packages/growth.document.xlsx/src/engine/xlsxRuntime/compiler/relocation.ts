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
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import type { RelativeBinding } from '../ast/relocation.js';

type Relationship={id:string;targetMode:string;target:string;type:string};
type Bindings={sourcePart:string;relationships:readonly Relationship[]};
function externalTargets(entries:Map<string,Uint8Array>) {
  const sets:readonly Bindings[]=parseOoxmlPackageModel(entries).relationshipSets;
  return new Map(sets.map(group=>[group.sourcePart,
    new Map(group.relationships.filter(r=>r.targetMode==='External').map(r=>[r.id,r]))]));
}

// Relocation is a detached compiler input. Preserve the original relationship
// type, ID, other relationships and the contents of the referenced workbooks.
export function writeWorkbookRelocation(entries:Map<string,Uint8Array>,plan:readonly RelativeBinding[]) {
  const original=externalTargets(entries);
  for (const [owner,group] of Map.groupBy(plan,v=>v.source)) {
    const upsert=group.map(({id,target,original:before})=>{
      const source=original.get(owner)?.get(id);
      if (!source || source.target!==before) throw new Error('源工作簿链接已更改，请重新另存');
      return {id,type:source.type,target,targetMode:'External' as const};
    });
    updateOoxmlRelationships(entries,owner,{upsert});
  }
  const written=externalTargets(entries);
  for (const {source,id,target}of plan)
    if(written.get(source)?.get(id)?.target!==target)throw new Error('未能保留源工作簿的相对链接');
}
