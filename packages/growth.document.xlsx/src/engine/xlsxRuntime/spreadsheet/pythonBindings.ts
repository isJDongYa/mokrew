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
import {freezeXlsxTree} from '../ast/workbookAst.js';
import {sha256Hex} from '@mokrew/document/metadata/sha256';
import {parseXlsxFormula,visitXlsxFormula} from '@mokrew/document/xlsx/formula-language';
import {resolveXlsxRows,resolveXlsxCells} from './worksheetGridXml.js';
import {decodeSpreadsheetText} from './spreadsheetText.js';
import {children,flag,guid,linkedParts,structure,text,xmlRoot,
  type Archive,type Element,type Graph,type Issue,type Part,type Sheet} from './linkedExtension.js';

const uri='http://schemas.microsoft.com/office/spreadsheetml/2023/python';
const role='http://schemas.microsoft.com/office/2023/09/relationships/Python';
const mime='application/vnd.ms-excel.python+xml';
const named=(e:Element,key:string)=>children(e,uri,key)[0];
const provider=/_xlfn\._xlws\.PY\s*\(/iu;
type Script={index:number;hasCode:boolean;parameterIndices:number[]};
type Formula={sheetId:string;sheetName:string;sheetPart:string;cell:string;scriptIndex:number;output:number;argumentCount:number};
type RecordPart=Part&{sha256:string;scripts:Script[];environment?:{id:string;userModified:boolean};formulas:Formula[]};
export type PythonBindings={items:RecordPart[];issues:Issue[]};

// A cheap prefilter in the existing namespace walk. Neither occurrences in
// strings nor inactive MCE branches can establish a binding on their own.
export const pythonCandidate=(e:Element)=>provider.test(text(e));
function readCode(e:Element){
  const code=named(e,'code');
  if(!code)return;
  if(children(code).length)throw new Error('invalid code element');
  return decodeSpreadsheetText(text(code));
}

// §2.3.10, §2.6.249–253. No script text is passed to the evaluator or exposed
// in the semantic projection. Only the parameter placeholders are decoded.
function readPart(entries:Archive,part:Part):RecordPart {
  const root=xmlRoot(entries,part.partPath,uri,'python',uri);
  structure(root,[],['environmentDefinition','pythonScripts','extLst']);
  const env=named(root,'environmentDefinition');
  let environment: { id: string; userModified: boolean; } | undefined;
  if(env){
    structure(env,['id'],['initialization','extLst']);
    const id=guid(env,'id'),init=named(env,'initialization');
    if(!init)throw new Error('missing environment initialization');
    structure(init,['userModified'],['code','extLst']);
    if(readCode(init)===undefined)throw new Error('missing environment initialization code');
    environment={id,userModified:flag(init,'userModified')};
  }
  const list=named(root,'pythonScripts');
  if(!list)throw new Error('missing pythonScripts');
  structure(list,[],['pythonScript'],'pythonScript');
  const scripts=children(list,uri,'pythonScript').map((script,index)=>{
    structure(script,[],['code','extLst']);
    const code=readCode(script),parameters=new Set<number>();
    for(const match of (code??'').matchAll(/%P([0-9]+)%/gu)){
      const n=Number(match[1]);
      if(n<2||n>253)throw new Error('invalid optional parameter in script '+index);
      parameters.add(n);
    }
    return {index,hasCode:code!==undefined,parameterIndices:[...parameters].sort((a,b)=>a-b)};
  });
  if(!scripts.length)throw new Error('empty pythonScripts');
  const bytes=entries.get(part.partPath);
  if (!bytes)throw new Error('Missing XLSX Python part');
  return {...part,sha256:sha256Hex(bytes),scripts,...optionalField('environment', environment),formulas:[]};
}

type Node = ReturnType<typeof parseXlsxFormula>;
const isPython=(node:Node): node is Extract<Node,{kind:'call'}> =>node.kind==='call'&&node.name==='PY'&&node.namespace?.toLowerCase()==='_xlfn._xlws.';
// §2.2.2 solo-function and py-params. A quoted string, a name "PY", or a
// PYTHON_* helper is not a reference to the Python script collection.
function binding(source:string){
  let root:Node;
  try{root=parseXlsxFormula(source)}
  catch{if(/^\s*_xlfn\._xlws\.PY\s*\(/iu.test(source))throw new Error('malformed PY formula');return}
  if(!isPython(root)){
    visitXlsxFormula(root,(node:Node)=>{if(isPython(node))throw new Error('PY must be a solo function');return true});
    return;
  }
  const args=root.arguments??[];
  const [index,mode]=args;
  if(args.length<2||args.length>254||index?.kind!=='number'||!/^[0-9]+$/u.test(index.lexical??'')||
    mode?.kind!=='number'||!/^[01]$/u.test(mode.lexical??'')||!Number.isSafeInteger(Number(index.lexical)))
    throw new Error('invalid PY parameters');
  for(const arg of args.slice(2))visitXlsxFormula(arg,(node:Node)=>{if(isPython(node))throw new Error('nested PY formula');return true});
  return {scriptIndex:Number(index.lexical),output:Number(mode.lexical),argumentCount:args.length};
}

export function inspectPythonBindings(entries:Archive,graph:Graph,workbook:string,sml:string,
  sheets:readonly Sheet[],candidates:ReadonlySet<string>):PythonBindings|undefined {
  const {parts,issues}=linkedParts(entries,graph,role,mime);
  const hasPart=!!(parts.length||issues.length);
  if(!hasPart&&!candidates.size)return;
  const items:RecordPart[]=[];
  for(const part of parts)try{
    if(part.sourcePart!==workbook)throw new Error('expected workbook source');
    if(parts.length!==1)throw new Error('ambiguous Python script collection');
    items.push(readPart(entries,part));
  }catch(error){
    issues.push({partPath:part.partPath,relationshipId:part.relationshipId,
      reason:error instanceof Error?error.message:'invalid Python part',severity:'error'});
  }
  return reconcile(items,issues,sheetFormulas(entries,sml,sheets,candidates));
}

type SourceFormula={sheet:Sheet;address:string;source:string};
function* sheetFormulas(entries:Archive,sml:string,sheets:readonly Sheet[],candidates:ReadonlySet<string>){
  for(const sheet of sheets){
    if(sheet.kind!=='worksheet'||!candidates.has(sheet.partPath))continue;
    const data=children(xmlRoot(entries,sheet.partPath,sml,'worksheet'),sml,'sheetData')[0];
    if(!data)continue;
    for(const row of resolveXlsxRows(data,sml)){
      for(const {element,address} of resolveXlsxCells(row.element,row.index,sml)){
        const formula=children(element,sml,'f')[0];
        if(formula&&pythonCandidate(formula))yield {sheet,address,source:text(formula)};
      }
    }
  }
}

function reconcile(items:RecordPart[],issues:Issue[],sources:Iterable<SourceFormula, void, void>){
  const hasPart=!!(items.length||issues.length);
  const record=items[0],used=new Set<number>();
  for(const {sheet,address,source} of sources){
    let call:ReturnType<typeof binding>;
    try{
      call=binding(source);
      if(!call)continue;
      if(!record)throw new Error('PY formula has no Python script collection');
      const script=record.scripts[call.scriptIndex];
      if(!script)throw new Error('invalid PY script index');
      const {argumentCount}=call;
      if(script.parameterIndices.some(i=>i>=argumentCount))throw new Error('missing optional PY argument');
      record.formulas.push({...call,cell:address,sheetId:sheet.id,sheetName:sheet.name,sheetPart:sheet.partPath});
      used.add(call.scriptIndex);
    }catch(error){
      // Legacy opaque provider expressions (e.g. PY("...")) without a
      // script collection must stay inert and round-trippable.
      issues.push({partPath:sheet.partPath,cell:address,relationshipId:record?.relationshipId??'',
        severity:hasPart||call?'error':'ignored',reason:error instanceof Error?error.message:'invalid PY formula'});
    }
  }
  if(record)for(const script of record.scripts)if(!used.has(script.index))issues.push({
    partPath:record.partPath,relationshipId:record.relationshipId,severity:'error',scriptIndex:script.index,
    reason:'unreferenced Python script '+script.index});
  return items.length||issues.length?{items,issues}:undefined;
}

type Cells={pages?:unknown;cells:readonly {reference:string;formula?:{text?:string}}[]};
type Workbook={sheets:readonly Sheet[];extensions:{python?:PythonBindings}};
type Edit={kind:string};
function* currentFormulas(workbook:Workbook,worksheets:ReadonlyMap<string,Cells>){
  for(const sheet of workbook.sheets){
    const model=worksheets.get(sheet.id);
    if(!model||model.pages||sheet.kind!=='worksheet')continue;
    for(const cell of model.cells){
      const source=cell.formula?.text;
      if(source&&provider.test(source))yield {sheet,address:cell.reference,source};
    }
  }
}

// Native cell edits change the semantic AST before the worksheet XML is
// materialized. Rebuild references after a transaction, not during a query.
// Normal workbooks without this provider never need a cell scan.
export function refreshPythonBindings<T extends {workbook:Workbook;worksheets:ReadonlyMap<string,Cells>}>(ast:T,commands:Edit[]):T{
  const {workbook,worksheets}=ast;
  const previous=workbook.extensions.python;
  if(!previous&&!commands.some(command=>'formula' in command && command.formula && typeof command.formula==='object' && 'text' in command.formula && typeof command.formula.text==='string' && provider.test(command.formula.text)))return ast;
  const items=(previous?.items??[]).map(item=>({...item,formulas:[]}));
  const structural=(previous?.issues??[]).filter(i=>!i.cell&&i.scriptIndex===undefined);
  const python=reconcile(items,structural,currentFormulas(workbook,worksheets));
  if(!previous&&!python)return ast;
  const extensions=Object.freeze({...workbook.extensions,python:freezeXlsxTree(python)});
  return Object.freeze({...ast,workbook:Object.freeze({...workbook,extensions})});
}
