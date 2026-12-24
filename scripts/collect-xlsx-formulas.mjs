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
// Extract a representative standalone expression from the local regression
// corpus. Skip references, volatile data and any function needing a provider.
import {observeXlsxCalls} from './xlsx-evaluation-observer.mjs';
import {installed} from './document-check.mjs';
import {appendFileSync} from 'node:fs';
import {basename} from 'node:path';
const {serializeXlsxFormula,visitXlsxFormula}=await installed('document/dist/xlsx/formula-language.js');
const out=process.env.XLSX_EXAMPLES;
if (!out) throw new Error('Set XLSX_EXAMPLES to a new JSON Lines file');
const script=basename(process.argv[1]);
const observed=new Map();
observeXlsxCalls((ast,value)=>{
  if (!['number','boolean','text','array'].includes(value?.kind)) return;
  const name=ast.name;
  if (!name || name.length>50 || observed.get(name)?.length>=6) return;
  let standalone=true;
  visitXlsxFormula(ast,node=>{
    if (['reference','range','axisRange','structured','name','externalName','spill'].includes(node.kind) ||
      /^(?:CUBE.*|RTD|WEBSERVICE|DDE|STOCKHISTORY|HYPERLINK|INDIRECT|OFFSET|RAND.*|TODAY|NOW|INFO|CELL|GETPIVOTDATA)$/iu.test(node.name??'')) standalone=false;
    return standalone;
  });
  if (!standalone) return;
  const formula=serializeXlsxFormula(ast);
  if (formula.length>300 || /https?:|file:|\\|[!\[\]]/iu.test(formula)) return;
  const list=observed.get(name)??[];
  if (!list.includes(formula)) list.push(formula);
  observed.set(name,list);
});
process.once('beforeExit',()=>{
  if (!observed.size) throw new Error('No standalone formulas observed in '+script);
  appendFileSync(out,JSON.stringify({script,examples:Object.fromEntries(observed)})+'\n');
});
