import type { DocumentTarget } from '@mokrew/contracts/document-engine';
import { formulaPolicy, formulaProfile } from './formulaCompatibility.js';
import { calculateXlsxModel } from './formulaCalculation.js';
import { measuredFunctions } from './formulaProfile.js';
import { trialInput, type WorkbookTrial } from './trialInput.js';

// Rules are registered by the format package. A document, a consumer and a
// projection request may select a target, but may never provide executable code.
export interface TrialRules {
  readonly functions?: (name:string)=>'unrecognized'|undefined;
  readonly indirect?: 'A1'|'R1C1';
  readonly cache?: 'keep-unavailable'|'report-error';
}
function rulesFor(target:Readonly<DocumentTarget>):TrialRules|undefined {
  if (measuredFunctions(target)) return {
    functions(name) { return formulaPolicy(name)?.risk==='unrecognized-name' ? 'unrecognized' : undefined },
  };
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
    functions:rules?.functions ? (localRules===rulesFor?formulaProfile:'local') : 'standard'};
  const result=calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings,{
    snapshot:true,signal,formulaEnvironment:{locale:target.language},trialRules:rules,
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
    const deps=result.dependencies(sheetId,cell);
    const value=point.kind==='error'?point.code:point.value??null;
    return {sheetId,cell,kind:point.kind,value,source,...(issue&&{code:issue.code}),
      dependencies:deps.slice(0,limit),dependencyCount:deps.length};
  });
  signal?.throwIfAborted();
  return structuredClone({target,policy,metrics:result.metrics,cells:output,
    diagnosticCount:result.diagnostics.length,diagnostics:result.diagnostics.slice(0,limit)});
}
