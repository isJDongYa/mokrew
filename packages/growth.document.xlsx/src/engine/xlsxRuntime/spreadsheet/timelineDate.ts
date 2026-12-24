import { xmlInstant as timelineInstant } from './xmlDateTime.js';
export { xmlDateTime as timelineDate, xmlInstant as timelineInstant } from './xmlDateTime.js';

export function timelineDay(value:string) {
  return new Date(timelineInstant(value)).toISOString().slice(0,10);
}

type Source={kind?:unknown;sheetName?:unknown;reference?:unknown;definedName?:unknown;connectionId?:unknown};
export function timelineSourceKey(source:Source) {
  if(source.kind==='external'&&source.connectionId!==undefined)return 'connection:'+source.connectionId;
  if(source.kind!=='worksheet')return;
  const fold=(raw:unknown)=>String(raw??'').toUpperCase();
  if(source.definedName)return 'table:'+fold(source.definedName);
  if(source.sheetName&&source.reference)return 'range:'+fold(source.sheetName)+'!'+fold(source.reference).replaceAll('$','');
  return undefined;
}
