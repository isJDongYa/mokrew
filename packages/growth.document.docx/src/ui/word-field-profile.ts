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
import type { WordFieldProfile as FieldProfile } from '../engine/docxRuntime/wordCommandInputs.js';

const valueLimits = [['name', 256], ['initials', 32], ['address', 4096]] as const;

type File = {id:string; workspaceId?:string; path?:string; version:string};

// User fields belong to one open workspace file. An unrelated file at the
// same path (or a Save As target) must not inherit names and addresses.
const sessions = new WeakMap<object,Map<string,FieldProfile>>();
function key(file:File) {
  return JSON.stringify([file.workspaceId,file.path,file.path ? undefined : file.id,file.version]);
}

export function wordFieldProfile(owner:object, file:File) {
  const id=key(file);
  return {
    read:():FieldProfile=>({...sessions.get(owner)?.get(id)}),
    save:(values:Record<string,string>)=>{
      const profile=validatedProfile(values);
      const store=sessions.get(owner) ?? new Map<string,FieldProfile>();
      if(Object.keys(profile).length)store.set(id,profile);
      else store.delete(id);
      sessions.set(owner,store);
    },
    saved:(updated:File)=>{
      if(file.id!==updated.id || file.path!==updated.path || file.workspaceId!==updated.workspaceId)return;
      const store=sessions.get(owner);
      const value=store?.get(id);
      if(!store||!value)return;
      store.delete(id);
      store.set(key(updated),value);
    },
  };
}

function validatedProfile(value: unknown): FieldProfile {
  if (!isObject(value)) throw new Error('Invalid Word field profile');
  const profile: FieldProfile = {};
  for (const [field, limit] of valueLimits) {
    const raw = value[field];
    if (raw === undefined) continue;
    if (typeof raw !== 'string') throw new Error('Invalid Word field profile');
    const text = raw.replace(/\r\n?/gu, '\n').trim();
    const malformed = field === 'address' ? /[\u0000-\u0008\u000b-\u001f]/u.test(text) : /[\u0000-\u001f]/u.test(text);
    if (malformed || text.length > limit) throw new Error('Invalid Word field profile');
    if (text) profile[field] = text;
  }
  return profile;
}
