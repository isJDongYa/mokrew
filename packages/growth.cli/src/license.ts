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
import { decodeJson } from '@mokrew/contracts/json-values';
import { record } from '@mokrew/contracts/schema';
import { readFileSync, statSync } from 'node:fs';
import { installation } from '@mokrew/tree/installation';
import { licenseInfo, licenseText, licensing, quote } from '@mokrew/tree/licensing';
import type { Input } from './commands.js';
import type { Result } from './conversation.js';

export function licenseCommand(path:string[], input:Input, directory:string):Result {
  const lang = input.flags.get('lang') ?? 'en';
  if (lang !== 'zh-CN' && lang !== 'en') throw new Error('语言应为 zh-CN 或 en');
  const release = installation();
  const verb = path.at(-1);
  if (verb === 'license') {
    const selected = ['third-party','source','components','sbom','notice','document'].filter(flag => input.flags.has(flag));
    if (selected.length > 1) throw new Error('一次只可选择一份文档');
    const key = selected[0] === 'document' ? String(input.flags.get('document')) + '-' + lang : selected[0] ?? lang;
    const body = licenseText(key,release);
    if (!body) throw new Error('未知许可文档');
    return {data:['source','components','sbom'].includes(key) ? decodeJson(body,record) : body,text:body.trimEnd()};
  }
  const [a,b,c,d,e] = input.positional;
  let data:unknown;
  if (verb === 'quote') {
    if (!a || !b || !/^\d+(?:\.\d{1,2})?$/u.test(a) || !/^\d+$/u.test(b)) throw new Error('请提供美元金额（最多两位小数）和席位数');
    const [whole,part=''] = a.split('.');
    data = quote(Number(whole)*100+Number(part.padEnd(2,'0')),Number(b));
  } else {
    const info = licenseInfo(release);
    const request:Record<string,unknown> = { action:verb };
    if (verb === 'import' || verb === 'verify') {
      if (!a) throw new Error('缺少凭证文件');
      const file = statSync(a);
      if (!file.isFile() || file.size > 65536) throw new Error('凭证文件无效');
      request.document = decodeJson(readFileSync(a,'utf8'),record);
    } else if (verb === 'accept') Object.assign(request,{termsId:a,name:b,authority:c,language:lang});
    else if (verb === 'check') Object.assign(request,{order:a,kind:b,operator:c,deployment:d,right:e});
    else if (verb !== 'status') Object.assign(request,{order:a,kind:b,operator:c,next:d,reason:e});
    data = licensing(directory,info,request);
  }
  return {data,text:JSON.stringify(data,null,2)};
}
