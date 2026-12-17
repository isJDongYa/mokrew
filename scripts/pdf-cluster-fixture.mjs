import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const engine=module=>import(pathToFileURL(resolve(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime',module+'.js')));
const {parsePdfDocumentAst:parse,applyPdfDocumentAstMutation,compilePdfDocumentAst}=await engine('document/pdfDocumentAst');
const {pdfDict,pdfRef}=await engine('editing/pdfSessionMutationValues');

export function pdfClusterVariant(input,{ligature=false,metrics='explicit',punctuation=false}) {
  const ast=parse(input);
  const change=(number,fn)=>({ref:pdfRef(number),value:fn(ast.model.resolve(pdfRef(number)))});
  const rewrite=(number,fn)=>change(number,s=>({...s,data:Buffer.from(fn(s.data.toString('latin1')),'latin1')}));
  const objects=[change(10,t=>{
    const entries={...t.entries};
    if(metrics!=='explicit')delete entries.W2;
    if(metrics==='default')delete entries.DW2;
    return pdfDict(entries);
  })];
  if(ligature){
    objects.push(rewrite(14,t=>t.replace('5B57','006600660069')));
    objects.push(rewrite(4,t=>t.replace('41810181028200','4181018102')));
  }
  if(punctuation)objects.push(rewrite(14,t=>t.replace('5B57','3001').replace('D83DDE80','3002')));
  return compilePdfDocumentAst(applyPdfDocumentAstMutation(ast,{objects}));
}
