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
import { optionalField } from '@mokrew/contracts/field-values';
import type {TrialRules} from '../spreadsheet/calculationTypes.js';
import type { DocumentTarget } from '@mokrew/contracts/document-engine';
import { formulaPolicy } from './formulas.js';
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { formulaProfile,measuredFunctions,measuredStorage,observedCall,lexicalProfile,profileVersion } from './profiles.js';
import { trialInput, type WorkbookTrial } from './trialInput.js';

// Rules are registered by the format package. A document, a consumer and a
// projection request may select a target, but may never provide executable code.
function rulesFor(target:Readonly<DocumentTarget>):TrialRules|undefined {
  const call=(node:Parameters<typeof observedCall>[0])=>observedCall(node,target)?.behavior;
  if (measuredStorage(target))return {call};
  if (measuredFunctions(target)) return {call,
    functions(name) { return formulaPolicy(name)?.risk==='unrecognized-name' ? 'unrecognized' : undefined },
  };
  return undefined;
}

type Model=Parameters<typeof calculateXlsxModel>;
type WorkbookSnapshot={workbook:Model[0];worksheets:Model[1];sharedStrings:Model[2]};
const limit=1024;
// Rebind from the frozen authoring revision for every trial. No dependency
// plan or formula result here may be installed back into the live session.
export function calculateTrial(ast:WorkbookSnapshot,request:WorkbookTrial,signal?:AbortSignal,
  localRules:(target:Readonly<DocumentTarget>)=>TrialRules|undefined=rulesFor) {
  signal?.throwIfAborted();
  const {target,cells}=trialInput(request);
  for (const {sheetId} of cells) {
    const model=ast.worksheets.get(sheetId);
    if(!model || model.opaqueSource) throw new Error('工作表不存在或不可读');
  }
  const rules=localRules(target);
  const policy={indirect:rules?.indirect??'A1',cache:rules?.cache??'keep-unavailable',
    functions:rules?.call&&measuredStorage(target)?lexicalProfile:rules?.functions ? (localRules===rulesFor?formulaProfile:'local') : 'standard'};
  const hidden=(sheetId:string,cell:string)=>{
    const [owner,address]=String(cell).split('!');
    const sheet=ast.worksheets.get(sheetId??owner);
    cell=address??cell;
    return sheet?.protection?.sheet && sheet.cellPresentations?.get(cell)?.resolvedStyle?.protection?.hidden;
  };
  const result=calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings,{
    snapshot:true,...optionalField('signal', signal),formulaEnvironment:{locale:target.language},...optionalField('trialRules', rules),
    preserveUnavailable:policy.cache==='keep-unavailable',
  });
  const executed=new Set(result.order);
  const output=cells.map(({sheetId,cell})=>{
    signal?.throwIfAborted();
    const key=sheetId+'!'+cell;
    const point=result.readAt(sheetId,cell);
    const issue=result.unavailableDetails.get(key);
    const cached=issue && policy.cache==='keep-unavailable' && point.kind!=='blank';
    const source=issue ? (cached?'cached':'unavailable') : (executed.has(key)||result.arrayFollowers.has(key))?'evaluated':'literal';
    const restricted=hidden(sheetId,cell);
    const deps=restricted?[]:result.dependencies(sheetId,cell);
    const value=point.kind==='error'?point.code:point.value??null;
    return {sheetId,cell,kind:point.kind,value,source,...(issue&&{code:issue.code}),...(restricted&&{restricted:true}),
      dependencies:deps.slice(0,limit),dependencyCount:deps.length};
  });
  signal?.throwIfAborted();
  const diagnostics=result.diagnostics.filter(d=>!d.sheetId || !hidden(d.sheetId,d.cell));
  return structuredClone({target,policy,metrics:result.metrics,cells:output,rulesVersion:profileVersion,
    calculation:{mode:ast.workbook.calculation?.mode??'auto',locale:target.language,
      dateSystem:ast.workbook.properties.dateSystem,isolated:true},
    diagnosticCount:diagnostics.length,diagnostics:diagnostics.slice(0,limit)});
}
