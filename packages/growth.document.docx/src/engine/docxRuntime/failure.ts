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
import { docxStage } from './diagnostics.js';

// Detailed errors remain available to the direct caller. The diagnostics
// channel only receives a stable category, never the message or command.
function category(error:Error & {code?:string}) {
  const kind=String(error.code??'');
  const detail=error.message;
  if(error.name==='AbortError'||kind==='ABORT_ERR'||/cancelled|aborted|取消/iu.test(detail))return 'cancelled';
  if(kind==='docx-closed'||kind==='docx-preview-closed')return 'closed';
  if(kind==='docx-signed'||/read.only|protected|locked|保护|只读|锁定/iu.test(detail))return 'read-only';
  if(/budget|resource-limit|timeout/u.test(kind)||/limit exceeded|too large|超限|上限/iu.test(detail))return 'limit';
  if(/conflict|mismatch|stale/u.test(kind)||/conflict|changed|out of date|stale|version|版本|失效|冲突/iu.test(detail))return 'conflict';
  if (error instanceof TypeError && /scope|selector|读取范围/u.test(detail))return 'invalid-structure';
  if(/invalid-resource/u.test(kind)||/resource|media|attachment|image data|图片数据|附件|资源/iu.test(detail))return 'resource';
  if(/not found|missing target|no such|没有.*节点|不存在/iu.test(detail))return 'target-missing';
  if(/unsupported|does not support|not supported|不支持/iu.test(detail))return 'unsupported';
  return 'invalid-structure';
}

export function docxFailure(error:unknown):never {
  if (!(error instanceof Error))throw error;
  const type=category(error);
  const retryable=['cancelled','limit','resource'].includes(type);
  const action=type==='conflict'?'refresh':type==='target-missing'?'relocate':retryable?'retry':'correct';
  docxStage('failure',type);
  if(Object.isExtensible(error)){
    if (!('category' in error) || error.category==null) Object.assign(error,{category:type});
    if (!('retryable' in error) || error.retryable==null) Object.assign(error,{retryable});
    if (!('action' in error) || error.action==null) Object.assign(error,{action});
    // AbortSignal.reason may be a DOMException with a read-only numeric code.
    if(!('code' in error) || error.code===undefined)Object.assign(error,{code:'docx-'+type});
  }
  throw error;
}
