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
// The retained value is evidence of a cache, not a replacement formula.
// With no anchor formula there is no trustworthy spill range or dependency set.
const code = 'XLSX_MISSING_ARRAY_FORMULA';
export const missingArrayCause = Object.freeze({ code:'#CALC!', name:'缺少动态数组公式' });

export function missingArrayDiagnostic(sheet:{id:string; name:string; partPath:string}, cell:string) {
  return Object.freeze({
    code, cell, sheetId:sheet.id, partPath:sheet.partPath, sourceNodeId:sheet.id+':cell:'+cell,
    message:sheet.name+'!'+cell+' 缺少动态数组公式，无法确认溢出范围和依赖关系。工作簿只读，已保留原件。',
  });
}

type Problem = ReturnType<typeof missingArrayDiagnostic>;
type Source = { parseDiagnostics?: readonly unknown[] };
export function missingArrayProblem(ast:Source) {
  return ast.parseDiagnostics?.find((item):item is Problem =>
    !!item && typeof item==='object' && 'code' in item && item.code===code);
}

export function requireArrayFormulas(ast:Source) {
  const problem = missingArrayProblem(ast);
  if (problem) throw Object.assign(new Error(problem.message), problem, { retryable:false });
}

export function missingArrayIssue(name:string, cell:{ reference:string; content?:{kind:string} }) {
  const cached = cell.content && cell.content.kind!=='blank';
  return { ...missingArrayCause, state:cached ? 'cached' as const : 'pending' as const, source:name+'!'+cell.reference };
}
