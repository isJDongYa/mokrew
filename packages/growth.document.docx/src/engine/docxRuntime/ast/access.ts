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
import { isObject, strings } from '@mokrew/contracts/field-values';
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
  if(!isObject(value)||typeof value.id!=='string'||!value.id.trim()||!strings(value.scopes))denyDocxRead();
  return {id:value.id,scopes:[...new Set(value.scopes)].sort()};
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
