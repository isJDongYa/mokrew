import type { CompatibilityIssue } from '@mokrew/contracts/document-engine';
import { branchSummary } from '../ast/worksheetBranches.js';
import type { XlsxReadAst } from '../ast/agentView.js';
import type { XlsxPackageSource } from '../ast/packageSource.js';

type Root=XlsxReadAst & {source:XlsxPackageSource};

// This guard is shared by incremental/full compilation, save-as relocation and
// ordinary saves. A damaged, untouched part may still be preserved verbatim.
export function saveProblems(ast:Root,changed:ReadonlySet<string>,rewrite=false) {
  const issues:CompatibilityIssue[]=[];
  const block=(code:string,object:string)=>issues.push({code,object,effect:'blocked'});
  if(changed.size||rewrite){
    for(const path of ast.source.signatureParts)block('signature-coverage',path);
    if(!ast.source.signatureParts.length)for(const link of ast.source.relationships)
      if(link.type.endsWith('/digital-signature/origin')&&link.mode==='Internal')
        block('signature-coverage',link.target);
  }
  for(const sheet of ast.workbook.sheets){
    const model=ast.worksheets.get(sheet.id);
    if(!model||!changed.has(sheet.partPath))continue;
    if(model.opaqueSource){block('unreadable-sheet',sheet.id);continue}
    const grid=branchSummary(ast.source.xmlParts.get(sheet.partPath));
    if(grid?.unavailable||grid?.competing&&!grid.sameAddresses)block('ambiguous-sheet-data',sheet.id);
  }
  for(const link of ast.source.diagnostics)
    if(changed.has(link.part) && link.issue)block('invalid-relationship',link.part+'#'+link.id);
  return issues;
}
export function checkWorkbookSave(ast:Root,changed:ReadonlySet<string>,rewrite=false) {
  const issues=saveProblems(ast,changed,rewrite);
  if(!issues.length)return;
  const signed=issues.some(item=>item.code==='signature-coverage');
  throw Object.assign(new Error(signed?'Remove digital signatures before rewriting this XLSX':
    '工作簿包含无法安全改写的数据分支或关系。请保留原件。'),{code:signed?'XLSX_SIGNED':'XLSX_UNSAFE_SAVE',issues});
}
