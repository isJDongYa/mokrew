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
import { isList } from '@mokrew/contracts/field-values';
import { object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

interface LocalFonts {
  queryLocalFonts?():Promise<{family:string}[]>;
}
declare global {
  interface Permissions { query(descriptor: {name:'local-fonts'}):Promise<PermissionStatus> }
}
let installed:string[]|undefined;

// Font enumeration is optional. A browser without permission keeps workbook and portable families.
export async function sheetInstalledFonts():Promise<string[]> {
  if (installed) return installed;
  const api: Window & LocalFonts = window;
  try {
    if (!api.queryLocalFonts || (await navigator.permissions.query({name:'local-fonts'})).state !== 'granted') return [];
    const families = (await api.queryLocalFonts()).map(font=>font.family.trim()).filter(Boolean);
    return installed = [...new Set(families)].sort((a,b)=>a.localeCompare(b));
  } catch { return [] }
}

const names:Record<string,string> = {
  '宋体':'songti st simsun','新宋体':'xinsongti xst nsimsun','黑体':'heiti ht simhei',
  '仿宋':'fangsong fs','楷体':'kaiti kt','隶书':'lishu ls','幼圆':'youyuan yy',
  '微软雅黑':'weiruanyahei wryh microsoftyahei','苹方-简':'pingfangjian pfj pf pingfangsc',
  '苹方-繁':'pingfangfan pff pingfangtc','华文宋体':'huawensongti hwst stsong',
  '华文楷体':'huawenkaiti hwkt stkaiti','华文细黑':'huawenxihei hwxh stxihei',
  '华文仿宋':'huawenfangsong hwfs stfangsong','华文黑体':'huawenheiti hwht stheiti',
  '华文中宋':'huawenzhongsong hwzs stzhongsong','华文行楷':'huawenxingkai hwxk stxingkai',
};
export function sheetFontMatch(name:string,query:string):boolean {
  const needle = query.replace(/[\s-]/gu,'');
  const normalized = name.toLowerCase().replace(/[\s-]/gu,'');
  return normalized.includes(needle) || Boolean(names[name]?.split(' ').some(alias=>alias.startsWith(needle)))
    || name.split(/[\s-]+/u).map(word=>word[0]).join('').toLowerCase().startsWith(needle);
}

export function sheetThemeFonts(theme:Fields, tools:OfficeTools) {
  return (['major','minor'] as const).flatMap(scheme=>{
    const group=object(object(theme.fonts)[scheme]);
    const value=stringValue(group.latin) || stringValue(group.eastAsian);
    const kind=tools.label(scheme==='major'?['标题','Headings']:['正文','Body']);
    return value?[{value,scheme,label:value+' · '+kind,paint:{fontFamily:value}}]:[];
  });
}

export function sheetPinnedFonts(key:string) {
  let pinned:string[]=[];
  try {
    const stored:unknown=JSON.parse(localStorage.getItem(key)??'[]');
    if (isList(stored)) pinned=[...new Set(stored.filter((item:unknown):item is string=>typeof item==='string'&&item.length>0&&item.length<=255))];
  } catch { /* Session-only pins when storage is unavailable. */ }
  return { get:()=>pinned, toggle(name:string) {
    pinned=pinned.includes(name)?pinned.filter(entry=>entry!==name):[name,...pinned];
    try { localStorage.setItem(key,JSON.stringify(pinned)) } catch { /* Keep the current menu usable. */ }
  }};
}
