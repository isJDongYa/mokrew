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
import { parseXlsxFormula, visitXlsxFormula } from '../spreadsheet/formulaLanguage.js';

// This is an observed input profile. Absence from it does not certify a function.
// No provider lookup, lexical search and replace, or stored result substitution.
import { formulaProfile } from './profiles.js';
const unresolved=new Set((
  'BETA.DIST BETA.INV CEILING.PRECISE CHISQ.DIST.RT CHISQ.INV.RT CHISQ.TEST COMBINA CONFIDENCE.NORM CONFIDENCE.T '+
  'ECMA.CEILING EFFECT ERF.PRECISE ERFC.PRECISE EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST '+
  'FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY '+
  'FORECAST.ETS.STAT FORECAST.LINEAR GAMMA GAMMA.DIST GAMMA.INV GAUSS HYPGEOM.DIST INTRATE ISO.CEILING '+
  'LOGNORM.DIST LOGNORM.INV MODE.SNGL MUNIT NEGBINOM.DIST NOMINAL PERMUTATIONA PHI POISSON.DIST PRICEDISC '+
  'QUARTILE.EXC QUARTILE.INC RECEIVED SKEW.P T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T '+
  'TBILLEQ TBILLPRICE TBILLYIELD WEIBULL.DIST YIELDDISC YIELDMAT Z.TEST'
).split(' '));
const distinctions=new Map<string,string>([
  ['RANK.AVG','rank'],['RANK.EQ','rank'],['AGGREGATE','array-context'],['TRANSPOSE','array-context'],
  ['MAXA','coercion'],['RATE','zero-root'],['ZTEST','tail-precision'],['PROPER','unicode-case'],
  ['FORMULATEXT','formula-spelling'],['IMSQRT','complex-text'],['FIELDVALUE','field-type'],['RMB','currency']
]);
export function formulaPolicy(name:string){
  const risk=unresolved.has(name)?'unrecognized-name':distinctions.get(name);
  if(!risk)return;
  return {profile:formulaProfile,risk,defaultAction:'preserve'};
}

type Node = ReturnType<typeof parseXlsxFormula>;
type Finding={name:string;risk:string;argumentKinds:string[];prefix:string;severity:string};
type Analysis={issues:Finding[];unparsed?:boolean};

// This profile is evidenced for SEQUENCE literal anchors only. Do not
// generalize it to arbitrary dynamic arrays, locale or namespace spelling.
export function arrayFormulaDisplay(source:string){
  if(/^_xlfn\.SEQUENCE\([0-9]+(?:,[0-9]+){0,3}\)$/u.test(source))return '{='+source.slice(6)+'}';
  return undefined;
}

export function analyzeFormulaCompatibility(text:string):Analysis {
  const issues:Finding[]=[];
  let ast:Node;
  try { ast=parseXlsxFormula(text); }
  catch { return {issues,unparsed:true}; }
  const range=ast.kind==='unary' && ast.operator==='@' ? ast.operand :
    ast.kind==='call' && ast.name==='SINGLE' && ast.arguments?.length===1 ? ast.arguments[0] : undefined;
  if(range?.kind==='range')return {issues:[{name:'SINGLE',risk:'implicit-intersection',severity:'critical',
    prefix:ast.kind==='call' ? ast.namespace??'' : ast.kind==='unary' ? ast.operator : '',argumentKinds:['range']}]};
  if(ast.kind==='range')return {issues:[{name:'SINGLE',risk:'bare-range',severity:'warning',
    prefix:'',argumentKinds:['range']}]};
  visitXlsxFormula(ast,(node:Node)=>{
    if(node.kind==='error'&&node.code==='#FIELD!'){
      issues.push({name:'#FIELD!',risk:'formula-loss',severity:'critical',prefix:'',argumentKinds:[]});
    }
    if(node.kind!=='call'||!node.name)return true;
    const name=node.name;
    const policy=formulaPolicy(name);
    if(!policy)return true;
    const risk=policy.risk==='rank'?(node.arguments?.[1]?.kind==='array'?'formula-loss':'rank-reference'):policy.risk;
    issues.push({name,risk,severity:risk==='formula-loss'?'critical':risk==='rank-reference'?'info':'warning',
      prefix:node.namespace??'',argumentKinds:(node.arguments??[]).map(v=>v.kind)});
    return true;
  });
  return {issues};
}

export function cellFormulaRisks(source:string|undefined, profile?:string) {
  if (source && (profile===undefined || profile===formulaProfile)) return analyzeFormulaCompatibility(source).issues;
  return undefined;
}
