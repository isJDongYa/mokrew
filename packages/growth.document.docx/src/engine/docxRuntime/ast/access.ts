import { isList } from '@mokrew/contracts/field-values';
// A trusted host may narrow a read to specific stories. A selector can
// further restrict a grant. It cannot supply or expand that grant.
export type DocxReadAccess=NonNullable<import('@mokrew/document/native').ReviewContext['access']>;
const bodyViews=new Set(['overview','section','body','outline','search','paragraph','table','cell','page','selection']);
const storyViews=new Set(['search','paragraph','table','cell']);

export function denyDocxRead():never {
  throw Object.assign(new Error('当前授权不包含此 Word 读取范围'),{code:'DOCUMENT_SCOPE_DENIED'});
}

export function docxReadAccess(value:unknown):DocxReadAccess|undefined {
  if (value===undefined)return;
  const item=value as Partial<DocxReadAccess>;
  if(!item||typeof item.id!=='string'||!item.id.trim()||!isList(item.scopes)||
    !item.scopes.every((s:unknown)=>typeof s==='string'))denyDocxRead();
  return {id:item.id,scopes:[...new Set<string>(item.scopes)].sort()};
}

export function checkDocxReadScope(access:DocxReadAccess|undefined,query:Record<string,unknown>) {
  if (!access)return;
  const body=access.scopes.includes('body'),comments=access.scopes.includes('comments');
  const {scope,storyId}=query;
  if (comments && scope==='comments')return;
  if (scope==='search' && storyId==='*' && (comments||body))return;
  if (typeof scope!=='string'||!bodyViews.has(scope))denyDocxRead();
  if (storyId!==undefined && storyId!=='word:story:body') {
    if(typeof storyId==='string' && storyId.startsWith('word:story:comment:') && comments && storyViews.has(scope))return;
    denyDocxRead();
  }
  if(!body)denyDocxRead();
}
