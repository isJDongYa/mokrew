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
import {sheetRange} from '@mokrew/document/sheet-layout';
import {parseXlsxFormula} from './formulaLanguage.js';
import type {XlsxReadAst} from '../ast/agentView.js';

// Moving a chart to another sheet qualifies its local names. Resolve the
// qualifier against the original sheet, never against a same-named field
// at the destination. External, 3-D and computed names remain opaque.
export function chartSourceRange(book:Pick<XlsxReadAst['workbook'],'sheets'|'definedNames'>,owner:string,source:string){
  const direct=sheetRange(source);
  if(direct||!book.definedNames.length)return direct;
  let node: ReturnType<typeof parseXlsxFormula>;
  try{node=parseXlsxFormula(source.trim().replace(/^=/u,''))}catch{return}
  if(node.kind!=='name'||node.workbook!==undefined||node.sheetEnd!==undefined)return;
  const qualifier=node.sheet?.toLowerCase();
  const scope=qualifier===undefined?owner:book.sheets.find(s=>s.name.toLowerCase()===qualifier)?.id;
  if(!scope)return;
  const name=node.name.toLowerCase();
  const named=book.definedNames.find(n=>n.scope.sheetId===scope&&n.name.toLowerCase()===name)
    ?? (qualifier===undefined?book.definedNames.find(n=>n.scope.kind==='workbook'&&n.name.toLowerCase()===name):undefined);
  const range=named&&sheetRange(named.formula);
  if(range&&range.sheet===undefined&&named?.scope.sheetId){
    const sheet=book.sheets.find(s=>s.id===named.scope.sheetId);
    return sheet&&{...range,sheet:sheet.name};
  }
  return range;
}
