import { parseXlsxFormula, visitXlsxFormula } from '@mokrew/document/xlsx/formula-language';

export const offlineProviderFunctions = new Set([
  'DDE','RTD','IMAGE','WEBSERVICE','STOCKHISTORY','CUBEKPIMEMBER','CUBEMEMBER','CUBEMEMBERPROPERTY','CUBERANKEDMEMBER',
  'CUBESET','CUBESETCOUNT','CUBEVALUE',
]);

type SourceNode = {kind:string;name?:string;workbook?:string;sheet?:string};

export function offlineFormulaSources(formula: string): string[] {
  if (!/\[|\b(?:DDE|RTD|IMAGE|WEBSERVICE|STOCKHISTORY|CUBE[A-Z]+)\s*\(/iu.test(formula)) return [];
  const sources = new Set<string>();
  try {
    const expression = parseXlsxFormula(formula);
    visitXlsxFormula(expression,(node:SourceNode) => {
      if (node.workbook !== undefined) {
        sources.add('['+node.workbook+']'+(node.sheet ?? ''));
      } else if (node.kind==='call' && node.name && offlineProviderFunctions.has(node.name)) sources.add(node.name);
      return true;
    });
  } catch { return [] }
  return [...sources];
}
