import type { DocumentTarget } from '@mokrew/contracts/document-engine';

export const formulaProfile='spreadsheet-compatibility-v1';

export function measuredFunctions(target:Readonly<DocumentTarget>) {
  return target.product==='desktop-sheets' && target.version==='12.1.29182' &&
    target.platform==='macos' && target.language==='zh-CN' && target.purpose!=='print';
}
