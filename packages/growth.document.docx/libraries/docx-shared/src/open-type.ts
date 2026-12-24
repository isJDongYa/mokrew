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
// A ligature choice is one token with a canonical ordering of its features.
// The compact form "all" replaces the four-feature spelling.
const ligatureFeatures = [
  ['standard','liga'],['contextual','clig'],['historical','hlig'],['discretional','dlig'],
] as const;
export const wordLigatures = Array.from({length:16},(_,mask)=>{
  const bits=ligatureFeatures.filter((_,index)=>!!(mask & (1<<index)));
  const value=mask===0?'none':mask===15?'all':bits.map(([name],i)=>
    i?name.charAt(0).toUpperCase()+name.slice(1):name).join('');
  return {value,features:bits.map(([,tag])=>tag)};
});
export function wordLigatureSettings(value:unknown,enabled:boolean):string|undefined {
  const option=wordLigatures.find(item=>item.value===value);
  if (!option) return;
  return ligatureFeatures.map(([,tag])=>'"'+tag+'" '+(enabled&&option.features.includes(tag)?1:0)).join(', ');
}
