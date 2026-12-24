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
import { installed } from './document-check.mjs';
// Read-only coverage of the local corpus. Never record source cell data.
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
const { createXlsxDocumentSession } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const [root,out]=process.argv.slice(2);
const rows=[],counts={};
for(const name of readdirSync(root).filter(n=>n.startsWith('xlsx-')).sort()){
  const data=readFileSync(join(root,name));
  const item={name,bytes:data.length,sha256:createHash('sha256').update(data).digest('hex')};
  let session;
  try {
    if(!/\.xl[st][xm]$/iu.test(name))item.status='resource';
    else {
      session=createXlsxDocumentSession(name,data,{preview:false,deferredResources:true});
      const ast=session.ast();
      item.sheets=ast.worksheets.size;
      item.opaque=[...ast.worksheets.values()].filter(s=>s.opaqueSource).length;
      item.diagnostics=ast.parseDiagnostics?.length??0;
      item.status=item.opaque?'opaque':'opened';
    }
  } catch(e) {
    item.status='rejected';
    item.code=e.code??e.name;
  } finally {session?.close();}
  counts[item.status]=(counts[item.status]??0)+1;
  rows.push(item);
}
writeFileSync(join(out,'本机样本读取.json'),JSON.stringify(rows,null,2)+'\n');
console.log(rows.length,counts);
if(!rows.length || !counts.opened) throw new Error('No sample workbooks were readable');
for (const item of rows) {
  const expected=/^xlsx-37-(agile|standard)-intake-vault\.xlsx$/u.test(item.name);
  if ((item.status==='rejected')!==expected || item.status==='opaque')
    throw new Error('Unexpected workbook status '+item.name+' '+item.status);
}
