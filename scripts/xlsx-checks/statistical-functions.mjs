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
import { xlsxReference } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import { test, after } from 'node:test';
import { readFileSync, writeFileSync } from 'node:fs';
import { blank, open, sheet, set, formula, batch, range, read, recalc, round, sha } from '../xlsx-function-roundtrip.mjs';
import {join} from 'node:path';
import {documentCheck} from '../document-check.mjs';
const {output} = documentCheck('xlsx', 'statistical-functions');
const paired = process.env.MOKREW_XLSX_REFERENCES ? xlsxReference('statistics','direct.xlsx') : undefined;

const file='statistics.xlsx', options={preview:false,formulaEnvironment:{locale:'zh-CN'}};
const num='#NUM!', div='#DIV/0!', bad='#VALUE!', na='#N/A';
const exp=Math.exp, sqrt=Math.sqrt, pi=Math.PI, g=1/sqrt(2*pi), q=.15865525393145705, z=1.9599639845400542;
const rows=[];
const old=new Set(('AVEDEV AVERAGEA AVERAGEIF AVERAGEIFS CORREL COUNTIF COUNTIFS DEVSQ FISHER FISHERINV FORECAST FREQUENCY GAMMALN GEOMEAN GROWTH HARMEAN INTERCEPT KURT LARGE LINEST LOGEST MAXA MINA NORMINV PEARSON PERMUT PROB RSQ SKEW SLOPE SMALL STANDARDIZE STDEVA STDEVPA STEYX TREND TRIMMEAN VARA VARPA').split(' '));
// Maximum explicit arguments. Count criteria pairs and optional parameters
// at the API boundary separately from cells contained in one reference.
const limits=new Map();
for(const [limit,names] of [
  [1,'FISHER FISHERINV GAMMA GAMMALN GAMMALN.PRECISE GAUSS NORM.S.INV PHI'],
  [2,'CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CORREL COUNTIF COVARIANCE.P COVARIANCE.S F.TEST FREQUENCY INTERCEPT LARGE NORM.S.DIST PEARSON PERCENTILE.EXC PERCENTILE.INC PERMUT PERMUTATIONA QUARTILE.EXC QUARTILE.INC RSQ SLOPE SMALL STEYX T.DIST.2T T.DIST.RT T.INV T.INV.2T TRIMMEAN'],
  [3,'AVERAGEIF BINOM.INV CHISQ.DIST CONFIDENCE.NORM CONFIDENCE.T EXPON.DIST F.DIST.RT F.INV F.INV.RT FORECAST FORECAST.LINEAR GAMMA.INV LOGNORM.INV NORMINV PERCENTRANK.EXC PERCENTRANK.INC POISSON.DIST RANK.AVG RANK.EQ STANDARDIZE T.DIST Z.TEST'],
  [4,'BINOM.DIST BINOM.DIST.RANGE F.DIST FORECAST.ETS.SEASONALITY GAMMA.DIST GROWTH LINEST LOGEST LOGNORM.DIST NEGBINOM.DIST NORM.DIST PROB T.TEST TREND WEIBULL.DIST'],
  [5,'BETA.INV HYPGEOM.DIST'],
  [6,'BETA.DIST FORECAST.ETS FORECAST.ETS.STAT'],
  [7,'FORECAST.ETS.CONFINT'],
  [254,'COUNTIFS'],
  [255,'AVEDEV AVERAGEA AVERAGEIFS DEVSQ GEOMEAN HARMEAN KURT MAXA MAXIFS MINA MINIFS MODE.MULT MODE.SNGL SKEW SKEW.P STDEV.P STDEV.S STDEVA STDEVPA VAR.P VAR.S VARA VARPA'],
])for(const name of names.split(' '))limits.set(name,limit);
const many=Array(255).fill(1).join(',');
const text=(name,args)=>name+'('+args+')';
const stored=(name,expr)=>old.has(name)?expr:'_xlfn.'+expr;
// Each main expression changes when A1 changes. Fixed examples are independent
// checks, never the results of asking another workbook function for the answer.
function add(name,args,start,first,change,second,examples){
  assert.ok(args.includes('A1'));
  const failure=args.replace(/A1(?::[A-Z]\d+)?/u,'1/0');
  const checks=[...examples,['',bad],[failure,div]];
  assert.ok(limits.has(name));
  const excess=Array(limits.get(name)+1).fill(1).join(',');
  if(!checks.some(([a])=>a===excess))checks.push([excess,bad]);
  assert.equal(new Set(checks.map(([a])=>a)).size,checks.length,name+' has duplicate assertions');
  rows.push({name,expr:text(name,args),start,first,change,second,
    examples:checks.map(([a,value])=>[text(name,a),value])});
}
const totals=[
  ['AVEDEV',2/3,4/9,[['1',0],['-1,0,1',2/3],['{1,3,TRUE,"2"}',1],['1000000000000000,1000000000000001',.5]]],
  ['DEVSQ',2,2/3,[['1',0],['-1,0,1',2],['1000000000000000,1000000000000001',.5],['1E308,-1E308',num],['10000000000000000,10000000000000002',2]]],
  ['GEOMEAN',Math.cbrt(6),Math.cbrt(12),[['1,2,4',2],['0,1',num],['-1',num],['1E300,1E-300',1]]],
  ['HARMEAN',18/11,9/4,[['2,6',3],['0,1',num],['-1',num],['1E300,1E-300',2E-300]]],
  ['SKEW',0,sqrt(3),[['1,2',div],['1,1,1',div],['2,1,2',-sqrt(3)],['1000000000000000,1000000000000.1E3,1000000000000.1E3',-sqrt(3)]]],
  ['SKEW.P',0,1/sqrt(2),[['1,2',div],['1,1,1',div],['2,1,2',-1/sqrt(2)]]],
];
for(const [name,first,changed,examples] of totals)add(name,'A1:A3',1,first,2,changed,[...examples,['"x"',bad],[many+',1',bad]]);
add('KURT','A1:A4',1,-1.2,2,-1.2892561983471074,[['1,2,3',div],['2,2,2,2',div],['0,0,0,1',4],[many+',1',bad]]);
for(const [name,first,second,array,direct] of [
  ['AVERAGEA',2,7/3,1,2],['MAXA',3,5,2,3],['MINA',1,-1,0,1],
])add(name,'A1:A3',1,first,name==='MAXA'?5:name==='MINA'?-1:2,second,[
  ['{2,TRUE,"3"}',array],['2,TRUE,"3"',direct],['C1:C4',name==='AVERAGEA'?1/3:name==='MAXA'?1:0],
  ['A9:A10',name==='AVERAGEA'?div:0],['"x"',bad],[many,1],[many+',1',bad]]);
for(const name of ['STDEV.S','STDEV.P','STDEVA','STDEVPA','VAR.S','VAR.P','VARA','VARPA']){
  const population=name.includes('P'), withText=name.endsWith('A'), sd=name.startsWith('S');
  const expected=v=>sd?sqrt(v):v;
  const d=population?3:2;
  add(name,'A1:A3',1,expected(2/d),2,expected(2/(3*d)),[
    ['1',population?0:div],['A9:A10',div],['1,TRUE,"3"',expected(8/(3*d))],
    ['{1,3,TRUE,"3"}',expected(withText?4.75/(population?4:3):2/(population?2:1))],
    ['1000000000000000,1000000000000001',expected(population?.25:.5)],
    ['1E308,-1E308',sd?(population?1E308:Math.SQRT2*1E308):num],
    ['"x"',bad],[many,0],[many+',1',bad]]);
}
add('TRIMMEAN','A1:A4,.5',1,2.5,5,3.5,[['{1,2,7,100},.49',27.5],['{1,2,7,100},.5',4.5],
  ['{1,2,3},0',2],['{1,2,3},1',num],['{1},-.1',num],['A9:A10,.1',div],['{1}, "x"',bad]]);
add('LARGE','A1:A4,2',1,3,5,4,[['{2,2,3},2',2],['{1,3,2},1.9',3],['A9:A10,1',num],['{1},0',num],['{1},2',num]]);
add('SMALL','A1:A4,2',1,2,5,3,[['{2,2,3},2',2],['{1,3,2},1.9',1],['A9:A10,1',num],['{1},0',num],['{1},2',num]]);
add('MODE.SNGL','A1:A4',2,2,3,3,[['{1,2,3}',na],['{3,3,1,1}',3],['TRUE,1,2',1],['"x",2',bad],['{1,TRUE,2}',na],[many,1],[many+',1',bad]]);
add('MODE.MULT','A1:A5',2,[[2],[4]],3,[[3],[4]],[['{1,2,3}',na],['{3,3,1}',3],['TRUE,1,2',1],['"x",2',bad],['{1,TRUE,2}',na],[many,1],[many+',1',bad]]);
for(const [name,v] of [['RANK.AVG',2.5],['RANK.EQ',2]]){
  add(name,'A1,{1,2,2,4}',2,v,4,1,[['1,{1,2,2,4},1',1],['2,{1,2,2,4},0',v],['2,{1,2,2,4},-1',v],
    ['5,{1,2,2,4}',na],['0,A9:A10',na],['1,{1},"x"',bad]]);
}
for(const kind of ['INC','EXC']){
  const inc=kind==='INC';
  add('PERCENTILE.'+kind,'{1,2,3,4,5},A1',.25,inc?2:1.5,.75,inc?4:4.5,[
    ['{1,2},0',inc?1:num],['{1,2},1',inc?2:num],['{3,1,2},.5',2],['{1,2,3},.1',inc?1.2:num],
    ['{-1E308,1E308},.5',0],['{1,2},1.1',num],['A9:A10,.5',num],['{1,2},"x"',bad]]);
  add('QUARTILE.'+kind,'{1,2,3,4,5},A1',1,inc?2:1.5,3,inc?4:4.5,[
    ['{1,2},0',inc?1:num],['{1,2},4',inc?2:num],['{3,1,2},2.9',2],['{1,2},5',num],['A9:A10,1',num]]);
  add('PERCENTRANK.'+kind,'{0,1,2,3},A1',1,inc?.333:.4,2,inc?.666:.6,[
    ['{0,1,2,3},1,1',inc?.3:.4],['{1,2,3},1',inc?0:.25],['{1,2,3},3',inc?1:.75],
    ['{3,1,2},1.5',inc?.25:.375],['{1,2,2,3},2',inc?.333:.4],['{1,2},.5',na],
    ['{1,2},1,0',num],['A9:A10,1',num]]);
}

// Criteria range shape, wildcard escaping, case, empty matches and argument caps.
const filters=Array(127).fill('B1:B4,">0"').join(',');
add('COUNTIF','A1:A4,">2"',1,2,5,3,[
  ['G1:G5,"a"',2],['G1:G5,"a?"',2],['G1:G5,"a*"',4],['G1:G5,"a~*"',1],['G1:G5,"a~?"',1],
  ['B1:B8,""',3],['B1:B5,">100"',0],['B1:B5,">0",1',bad]]);
add('COUNTIFS','A1:A4,">2",B1:B4,"<8"',1,1,5,2,[
  ['B1:B4,">0",B1:B4,"<6"',2],['B1:B4,">0",B1:B3,"<6"',bad],['B1:B4,">0",1',bad],
  ['G1:G5,"a?",B1:B5,">6"',1],['B1:B8,""',3],[filters,4],[filters+',B1:B4,1',bad]]);
add('AVERAGEIF','A1:A4,">2",B1:B4',1,7,5,16/3,[
  ['B1:B4,">2"',6],['B1:B4,">2",',6],['G1:G5,"a*",B1',5.5],['B1:B4,">8"',div],
  ['B1:B4,">0",A9:A12',div],['{1,1,1},1,{1E16,1,-1E16}',1/3],['{1,1},1,{1E308,1E308}',1E308],['B1:B4,1,2,3',bad]]);
for(const [name,first,next,empty,wild,all] of [
  ['AVERAGEIFS',7,16/3,div,5.5,5],['MAXIFS',4,5,0,10,8],['MINIFS',2,1,0,2,2],
]){
  const avg=name==='AVERAGEIFS';
  const args=avg?'B1:B4,A1:A4,">2",B1:B4,"<10"':'A1:A4,B1:B4,">0"';
  add(name,args,avg?1:2,first,name==='MINIFS'?1:5,next,[
    ['B1:B4,B1:B4,">8"',empty],['B1:B5,G1:G5,"a*"',wild],
    ['B1:B3,B1:B4,"<9"',bad],['B1:B4,B1:B4,">0",B1:B3,1',bad],
    ['B1:B4,B1:B4',bad],['B1:B4,'+filters,all],['B1:B4,'+filters+',B1:B4,1',bad],
    ...(avg?[['{1E16,1,-1E16},{1,1,1},1',1/3],['{1E308,1E308},{1,1},1',1E308]]:[])]);
}
add('BETA.DIST','A1,1,2,TRUE',.5,.75,.25,.4375,[
  ['.25,1,2,FALSE',1.5],['2,1,2,TRUE,,4',.75],['3,1,2,FALSE,2,4',.5],
  ['0,1,2,FALSE',2],['1,1,2,TRUE',1],['.5,0,1,TRUE',num],['1,2,-1,FALSE',num],
  ['0,2,1,TRUE,0,0',num],['-1,2,2,TRUE',num],['"x",1,1,TRUE',bad],['1,2,1',bad]]);
add('BETA.INV','A1,1,2',.5,1-Math.SQRT1_2,.75,.5,[
  ['1,1,1',1],['1,1,1,2,4',4],['.5,1,1,,4',2],['1E-100,2,1',1E-50],['.5,1,1,-1E308,1E308',0],
  ['0,2,1',num],['.1,0,1',num],['.1,1,0',num],['.1,1,1,4,3',num],['"x",1,1',bad]]);
add('BINOM.DIST','A1,4,.5,TRUE',1,5/16,2,11/16,[
  ['2,4,.5,FALSE',6/16],['2.1,4.9,.5,TRUE',11/16],['0,4,0,FALSE',1],['4,4,1,TRUE',1],
  ['0,100,.5,FALSE',2**-100],['-1,4,.5,TRUE',num],['5,4,.5,FALSE',num],['1,4,2,TRUE',num],['1,4,"x",TRUE',bad]]);
add('BINOM.DIST.RANGE','4,.5,1,A1',1,4/16,2,10/16,[
  ['4,.5,2',6/16],['4,.5,0,4',1],['4,.5,1,3',14/16],['100,.5,99,100',101*2**-100],
  ['4,1,2,4',1],['4,0,0,3',1],['4,.5,2,1',num],['4,.5,1,5',num],['4,1.2,1',num],['"x",.5,1',bad]]);
add('BINOM.INV','6,.5,A1',.5,3,.75,4,[
  ['3,.5,.125',0],['3,.5,.126',1],['100,.5,1-2^-53',89],['0,.5,.2',0],['-1,.5,.5',num],
  ['3,0,.1',num],['3,1,.5',num],['3,.5,0',num],['3,.5,1',num],['3,"x",.5',bad]]);
const chi=.4999981193680548387, t1=.1586552539435555876;
add('CHISQ.DIST','A1,2,TRUE',2,1-exp(-1),4,1-exp(-2),[
  ['1E10,1E10,TRUE',1-chi],['0,2,FALSE',.5],['0,4,FALSE',0],['2,2.9,FALSE',exp(-1)/2],
  ['-1,2,TRUE',num],['1,0,TRUE',num],['1,10000000001,TRUE',num],['1,"x",TRUE',bad]]);
add('CHISQ.DIST.RT','A1,2',2,exp(-1),4,exp(-2),[
  ['1E10,1E10',chi],['0,2',1],['200,2',exp(-100)],['2,2.9',exp(-1)],['1,0',num],['1,10000000001',num],['1,"x"',bad]]);
for(const name of ['CHISQ.INV.RT','CHISQ.INV']){
  const right=name.endsWith('RT');
  add(name,'A1,2',.5,2*Math.LN2,.25,-2*Math.log(right?.25:.75),[
    ['.5,1E10',9999999999.333334],[right?'1,2':'0,2',0],[right?'0,2':'1,2',num],
    ['1.01,2',num],['-.01,2',num],['.5,0',num],['.5,"x"',bad],
    ...(right?[['1E-200,2',400*Math.LN10]]:[['.5,10000000001',num]])]);
}
add('CHISQ.TEST','A1:A2,{2;2}',2,1,4,.15729920705028513,[
  ['{2,3;3,2},{2.5,2.5;2.5,2.5}',.5270892568655381],['{1,2},{0,2}',div],['{1,2},{-1,2}',num],
  ['{1,2},{1,2;2,1}',na],['{1},{2}',na]]);
add('CONFIDENCE.NORM','.05,A1,4',2,z,4,2*z,[
  ['.05,1,1',z],['.05,2,4.9',z],['0,1,4',num],['1,1,4',num],['.5,0,4',num],['.5,1,0',num],['.5,"x",1',bad]]);
add('CONFIDENCE.T','.5,A1,2',1,Math.SQRT1_2,2,Math.SQRT2,[
  ['.05,1,11',2.2281388519862747/sqrt(11)],['.5,1,2.9',Math.SQRT1_2],['.05,1,1',div],
  ['.05,1,0',num],['0,1,4',num],['1,1,4',num],['.5,0,4',num],['.5,"x",1',bad]]);
add('EXPON.DIST','A1,2,TRUE',0,0,.5,1-exp(-1),[
  ['0,2,FALSE',2],['.5,2,FALSE',2*exp(-1)],['1E-15,2,TRUE',-Math.expm1(-2E-15)],
  ['-1,2,TRUE',num],['1,0,TRUE',num],['1,"x",FALSE',bad]]);
add('F.DIST','A1,2,2,TRUE',1,.5,3,.75,[
  ['1,2,1E10,TRUE',-Math.expm1(-5E9*Math.log1p(2E-10))],['0,2,2,FALSE',1],['1,2,2,FALSE',.25],['3,2.9,2,TRUE',.75],['-1,2,2,TRUE',num],
  ['1,0,2,TRUE',num],['1,2,0,TRUE',num],['1,"x",2,TRUE',bad]]);
add('F.DIST.RT','A1,2,2',1,.5,3,.25,[
  ['1,2,1E10',exp(-5E9*Math.log1p(2E-10))],['0,2,2',1],['1E100,2,2',1E-100],['-1,2,2',num],['1,0,2',num],['1,2,0',num],['1,"x",2',bad]]);
for(const name of ['F.INV','F.INV.RT']){
  const right=name.endsWith('RT');
  add(name,'A1,2,2',.5,1,.25,right?3:1/3,[
    ['.5,1E10,2',2E-10/Math.expm1(2E-10*Math.LN2)],
    ['.5,2,1E10',right?num:5E9*Math.expm1(2E-10*Math.LN2)],[right?'1,2,2':'0,2,2',0],[right?'0,2,2':'1,2,2',num],['1.1,2,2',num],['-.1,2,2',num],
    ['.5,0,2',num],['.5,2,0',num],['.1,"x",2',bad]]);
}
add('F.TEST','A1:A2,{1,2}',1,1,0,4*Math.atan(.5)/pi,[
  ['{1,2,3},{2,4,6}',.4],['{1,2},{2,4}',4*Math.atan(.5)/pi],['{1},{1,2}',div],['{1,1},{1,2}',div],['{1,2},{1,1}',div]]);
add('FISHER','A1',0,0,.5,Math.log(3)/2,[['-.5',-Math.log(3)/2],['1',num],['-1',num],['2',num],['"x"',bad]]);
add('FISHERINV','A1',0,0,Math.log(3)/2,.5,[['-.43',-.40532130868946296],['-1',-.7615941559557649],['500',1],['-500',-1],['"x"',bad]]);

add('GAMMA','A1',1,1,5,24,[['.5',sqrt(pi)],['-.5',-2*sqrt(pi)],['-1.5',4*sqrt(pi)/3],
  ['0',num],['-2',num],['172',num],['"x"',bad]]);
add('GAMMA.DIST','A1,1,2,TRUE',0,0,2,1-exp(-1),[
  ['2,1,2,FALSE',exp(-1)/2],['0,1,2,FALSE',.5],['0,2,2,FALSE',0],['1E-40,1,1,TRUE',1E-40],
  ['-1,1,1,TRUE',num],['1,0,1,TRUE',num],['1,1,0,TRUE',num],['"x",1,1,FALSE',bad]]);
add('GAMMA.INV','A1,1,2',.5,2*Math.LN2,.75,4*Math.LN2,[
  ['0,1,1',0],['1E-30,1,1',1E-30],['1,1,1',num],['-.1,1,1',num],['.5,0,1',num],['.5,1,0',num],['"x",2,2',bad]]);
for(const name of ['GAMMALN','GAMMALN.PRECISE'])add(name,'A1',1,0,5,Math.log(24),[
  ['.5',.5*Math.log(pi)],['4.5',2.453736570842443],['172',711.71472580229],['0',num],['-.5',num],['"x"',bad]]);
add('GAUSS','A1',0,0,1,.5-q,[['-1',q-.5],['1E-20',g*1E-20],['10',.5],['"x"',bad]]);
add('PHI','A1',0,g,1,g*exp(-.5),[['-1',g*exp(-.5)],['30',g*exp(-450)],['100',0],['"x"',bad]]);
add('HYPGEOM.DIST','A1,2,2,4,TRUE',0,1/6,1,5/6,[
  ['1,2,2,4,FALSE',2/3],['1.2,2.9,2.9,4.4,TRUE',5/6],['2,2,2,4,TRUE',1],
  ['0,1,0,2,FALSE',num],['-1,2,2,4,FALSE',num],['0,2,4,5,FALSE',num],
  ['1,0,2,4,FALSE',num],['1,3,1,2,TRUE',num],['1,2,5,4,TRUE',num],['1,2,"x",4,FALSE',bad]]);
add('LOGNORM.DIST','1,A1,1,TRUE',0,.5,1,q,[
  ['1,0,1,FALSE',g],['2,0,1,FALSE',g*exp(-(Math.LN2**2)/2)/2],['0,0,1,FALSE',num],
  ['-1,0,1,TRUE',num],['1,0,0,TRUE',num],['"x",0,1,TRUE',bad]]);
add('LOGNORM.INV','.5,A1,1',0,1,1,Math.E,[
  ['.975,0,1',exp(z)],['0,0,1',num],['1,0,1',num],['.5,0,0',num],['"x",0,1',bad]]);
add('NEGBINOM.DIST','A1,2,.5,TRUE',0,.25,1,.5,[
  ['1,2,.5,FALSE',.25],['1.9,2.2,.5,TRUE',.5],['0,2,0,FALSE',0],['0,2,1,FALSE',1],
  ['2,1,1,TRUE',1],['-1,2,.5,FALSE',num],['1,0,.5,TRUE',num],['1,1,1.1,TRUE',num],['1,1,"x",FALSE',bad]]);
add('NORM.DIST','A1,0,1,TRUE',0,.5,-1,q,[
  ['2,2,2,FALSE',g/2],['2,0,2,FALSE',g*exp(-.5)/2],['-1E308,1E308,1E308,TRUE',.022750131948179207],
  ['-30,0,1,TRUE',4.906713927148187E-198],['1,0,0,TRUE',num],['1,0,-1,TRUE',num],['1,"x",1,TRUE',bad]]);
add('NORM.S.DIST','A1,TRUE',0,.5,1,1-q,[
  ['0,FALSE',g],['-1,FALSE',g*exp(-.5)],['-37,TRUE',5.725571222524577E-300],['"x",TRUE',bad],['1',bad]]);
add('NORM.S.INV','A1',.5,0,.975,z,[
  ['.025',-z],['1E-300',-37.0470962993612],['0',num],['1',num],['-.1',num],['"x"',bad]]);
add('NORMINV','A1,10,2',.5,10,.975,10+2*z,[
  ['.025,0,1',-z],['1E-60,0,1',-16.39727821271871],['0,0,1',num],['1,0,1',num],
  ['.5,0,0',num],['.5,0,-1',num],['"x",0,1',bad]]);
add('STANDARDIZE','A1,10,2',10,0,8,-1,[['1E308,-1E308,1E308',2],['2,0,0',num],['1,0,-1',num],['"x",0,1',bad]]);
add('PERMUT','5,A1',1,5,2,20,[['3,0',1],['4.9,2.1',12],['6,5',720],['2,3',num],['-1,1',num],
  ['1,-1',num],['171,171',num],['"x",2',bad]]);
add('PERMUTATIONA','3,A1',1,3,2,9,[['3,0',1],['4.9,2.1',16],['2,3',8],['0,0',1],['0,3',num],
  ['-1,1',num],['1,-1',num],['1000,1000',num],['"x",2',bad]]);
add('POISSON.DIST','A1,1,TRUE',0,exp(-1),1,2*exp(-1),[
  ['1.9,1,FALSE',exp(-1)],['0,0,TRUE',1],['0,0,FALSE',1],['1,0,FALSE',0],['-1,1,FALSE',num],
  ['1,-1,FALSE',num],['"x",1,TRUE',bad]]);
add('PROB','{1,2,3},{.2,.3,.5},A1',1,.2,2,.3,[
  ['{1,2,3},{.2,.3,.5},1,2',.5],['{1,2,3},{.2,.3,.5},3,',.5],['{1,2},{.5,.5},3',0],
  ['{1,2},{.5,.5},2,1',0],['{1,2},{0,1},1',num],['{1,2},{.2,.5},1',num],['{1,2},{1},1',na],
  ['{1,2},{.5,.5},"x"',bad]]);
add('T.DIST','A1,1,TRUE',0,.5,1,.75,[
  ['1,1E10,TRUE',1-t1],['1,1E10,FALSE',.24197072450704482],['0,1,FALSE',1/pi],['-1,1,TRUE',.25],
  ['1,1.9,FALSE',1/(2*pi)],['1,0,TRUE',num],['"x",2,FALSE',bad]]);
add('T.DIST.RT','A1,1',0,.5,1,.25,[
  ['1,1E10',t1],['-1,1',.75],['1E160,1',1E-160/pi],['1,0',num],['1,"x"',bad]]);
add('T.DIST.2T','A1,1',0,1,1,.5,[['1,1E10',2*t1],['1,1.9',.5],['-1,1',num],['1,0',num],['1,"x"',bad]]);
add('T.INV','A1,1',.5,0,.25,-1,[['.75,1',1],['.975,10',2.2281388519862747],
  ['0,1',num],['1,1',num],['.1,0',num],['"x",2',bad]]);
add('T.INV.2T','A1,1',1,0,.5,1,[['.05,10',2.2281388519862747],['0,1',num],['1.1,1',num],['.1,0',num],['"x",2',bad]]);
add('T.TEST','{1,2,3},{2,4,8},A1,3',1,.13317364186757115,2,.2663472837351423,[
  ['{1,2,3},{2,4,8},2,1',.15672595728843218],['{1,2,3},{2,4,8},2,2',.22412238564949704],
  ['{1,2,3},{2,4,8},2.9,3.1',.2663472837351423],['{1,2},{1,2,3},2,1',na],
  ['{1,2},{2,3},2,1',div],['{1,2},{1,2},3,1',num],['{1,2},{1,2},1,4',num],['{1,2},{1,2},"x",1',bad]]);
add('WEIBULL.DIST','A1,2,1,TRUE',0,0,1,1-exp(-1),[
  ['1,2,1,FALSE',2*exp(-1)],['0,1,2,FALSE',.5],['1E-50,2,1,TRUE',1E-100],
  ['-1,1,1,TRUE',num],['1,0,1,TRUE',num],['1,1,0,TRUE',num],['1,"x",1,TRUE',bad]]);
add('Z.TEST','{1,2,3},A1',1,.0416322583317752,2,.5,[
  ['{1,2,3},3',.9583677416682248],['{1,2,3},1.5,',.19323811538561633],['{1},2,1',1-q],
  ['A9:A10,2',na],['{1},1',div],['{1,2},2,0',num],['{1,2},2,-1',num],['{1,1},1',div],['{1,2},"x"',bad]]);

// Pairwise regression against analytic lines, a perturbation of the first
// ordinate, a constant axis and adjacent integers at a large common offset.
const tight='{1000000000000000,1000000000000001,1000000000000002}';
for(const [name,v,w,tightValue] of [
  ['CORREL',1,sqrt(3)/2,1],['PEARSON',1,sqrt(3)/2,1],['RSQ',1,.75,1],
  ['INTERCEPT',0,4/3,-1E15],['SLOPE',.5,.25,1],['STEYX',0,sqrt(1/6),0],
  ['COVARIANCE.P',4/3,2/3,2/3],['COVARIANCE.S',2,1,1],
]){
  const cov=name.startsWith('COVARIANCE'),corr=['CORREL','PEARSON','RSQ'].includes(name);
  add(name,'A1:A3,B1:B3',1,v,2,w,[
    ['{0,1,2},'+tight,tightValue],['{1,2,3},{1,1,1}',cov?0:div],
    ['{1,2,3},{1,2}',na],['{1},{1}',name==='COVARIANCE.P'?0:div],
    ['{1,1,1},{1,2,3}',corr?div:name==='INTERCEPT'?1:0],
    ['{1,2,"x",3},{1,2,100,3}',cov?(name.endsWith('P')?2/3:1):name==='INTERCEPT'||name==='STEYX'?0:1],
  ]);
}
for(const name of ['FORECAST','FORECAST.LINEAR'])add(name,'A1,{2,4,6},{1,2,3}',4,8,5,10,[
  ['1000000000000003,{0,1,2},'+tight,3],['-1,{1,3,5},{0,1,2}',-1],['1,{2,2},{1,1}',div],
  ['1,{2,3},{1,2,3}',na],['1,A9:A10,B9:B10',na],['"x",{1,2},{2,3}',bad]]);
add('FREQUENCY','A1:A4,{1;3}',1,[[1],[2],[1]],5,[[0],[2],[2]],[
  ['{1,2,3,4,5},{1;3;4}',[[1],[2],[1],[1]]],['{1,2,3,4},{3;1}',[[2],[1],[1]]],
  ['{1,TRUE,"3",4},{2}',[[1],[1]]],['A9:A10,{1;2}',[[0],[0],[0]]],['{1,2,3},A9:A10',3],['1',bad]]);
add('LINEST','A1:A3,{1;2;3}',1,[[1,0]],2,[[.5,4/3]],[
  ['{1,3,5}',[[2,-1]]],['{2;4;6},,FALSE',[[2,0]]],
  ['{1;3;4;7},{0;1;2;3},TRUE,TRUE',[[1.9,.9],[sqrt(.07),sqrt(.245)],[.9626666666666667,sqrt(.35)],[18.05/.35,2],[18.05,.7]]],
  ['{3;5;6;8},{0,0;1,0;0,1;1,1}',[[3,2,3]]],
  ['{0,1,2},'+tight,[[1,-1E15]]],['{1,2,3},{1,2}',bad],['{1,2,"x"}',bad]]);
add('LOGEST','A1:A2,{0;1}',1,[[2,1]],2,[[1,2]],[
  ['{2;4;8}',[[2,1]]],['{3,6,12},{0,1,2}',[[2,3]]],['{2,4,8},,FALSE',[[2,1]]],
  ['{1,0,3}',num],['{1,-1,3}',num],['{1,2,3},{1,2}',bad]]);
add('TREND','A1:A3,{1;2;3},{4,5}',1,[[4,5]],2,[[10/3,23/6]],[
  ['{2;4;6}',[[2],[4],[6]]],['{2,4,6},,{4;5},FALSE',[[8],[10]]],
  ['{3;5;6;8},{0,0;1,0;0,1;1,1},{1,2;2,1}',[[11],[10]]],
  ['{0,1,2},'+tight+',{1000000000000003}',3],['{1,2,3},{1,2}',bad],['{1,2,3},,{"a"}',bad]]);
add('GROWTH','A1:A2,{0;1},{2;3}',1,[[4],[8]],2,[[2],[2]],[
  ['{2,4,8}',[[2,4,8]]],['{2;4;8},,{4,5},FALSE',[[16,32]]],['{3,6,12},{0,1,2},{3,4}',[[24,48]]],
  ['{1,0,2}',num],['{1,-2,3}',num],['{1,2,3},{1,2}',bad]]);
// With a linear prefix and a disturbance only at the last point the
// one-step residual vector is [0,0,2], independent of smoothing parameters.
const line='{2;4;6;8},{1;2;3;4}', last='{1;2;3;6},{1;2;3;4}';
add('FORECAST.ETS','A1,'+line,5,10,6,12,[
  ['5,{8;4;2;6},{4;2;1;3}',10],['5,{2;4;8},{1;2;4},0,1',10],
  ['5,{2;3;5;6;8},{1;2;2;3;4},0,1,0',10],['5,{2;1;3;6;8},{1;2;2;3;4},0,1,7',10],
  ['11,{2;4;8;10;12;16;20},{1;2;4;5;6;8;10},0,1',22],['5,{2;4;10},{1;2;5}',num],['5,{2;4},{1;2;3}',na],['3,'+line,num],
  ['5,'+line+',8761',num],['5,'+line+',-1',num],['5,'+line+',0,2',num],['5,'+line+',0,1,8',num]]);
add('FORECAST.ETS.CONFINT','5,'+last+',A1,0',.95,z*2/sqrt(3),.9,1.6448536269514722*2/sqrt(3),[
  ['5,'+line,0],['5,'+last+',,0',z*2/sqrt(3)],
  ['5,{2;3;5;6;8},{1;2;2;3;4},.95,0,1,0',0],['5,{2;4;8},{1;2;4},.95,0,1',0],['5,'+last+',0',num],['5,'+last+',1',num],
  ['3,'+line,num],['5,{1,2},{1,2,3}',na],['5,'+line+',.8,0,2',num]]);
add('FORECAST.ETS.SEASONALITY','A1*{1;3;1;3;1;3},{1;2;3;4;5;6}',0,0,1,2,[
  [line,0],['{2;3;5;6;8},{1;2;2;3;4},1,0',0],['{2;4;8},{1;2;4},1',0],
  ['{1;3;7;1;3;7;1;3;7},{1;2;3;4;5;6;7;8;9}',3],['{1,2,3},{1,2}',na],
  ['{1,2,3},{1,2,6}',num],[line+',2',num],[line+',1,8',num]]);
add('FORECAST.ETS.STAT',last+',A1,0',6,2/3,7,2/sqrt(3),[
  ['{2;3;5;6;8},{1;2;2;3;4},7,0,1,0',0],['{2;4;8},{1;2;4},7,0,1',0],
  [line+',4',0],[line+',5',0],[line+',6',0],[line+',7',0],[line+',8',1],
  [last+',4,0',.4],[last+',5,0',2/15],['{2,4,6,8},{2,4,6,8},8',2],
  [line+',0',num],[line+',9',num],[line+',7,8761',num],['{1,2},{1,2,3},7',na]]);

const query=(s,scope,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:sheet,cell}}).xlsx.items;
const at=(col,row)=>String.fromCharCode(col+65)+(row+1);
const matrix=x=>Array.isArray(x)?x:[[x]];
const report={names:rows.map(r=>r.name).sort(),examples:rows.reduce((sum,r)=>sum+r.examples.length,0),cases:[],edges:[]};
assert.equal(report.names.length,104);
assert.equal(new Set(report.names).size,104);
function command(ref,expr,target){
  if(!Array.isArray(target))return formula(ref,expr);
  const end=at(ref.charCodeAt(0)-65+target[0].length-1,Number(ref.slice(1))+target.length-2);
  return {...set(ref,null),formula:{kind:'array',text:expr,range:ref+':'+end}};
}
function verify(t,ref,target,expr){
  const m=matrix(target);
  const x=ref.charCodeAt(0)-65,y=Number(ref.slice(1))-1;
  if (Array.isArray(target)) {
    const f=read(t,ref).formula;
    assert.ok(['array','dynamicArray'].includes(f.kind));
    assert.equal(f.range,ref+':'+at(x+m[0].length-1,y+m.length-1));
  }
  const results=m.map((row,i)=>row.map((value,j)=>{
    const address=at(x+j,y+i);
    const cell=read(t,address), label=expr+' '+address+' expected '+value+', got '+cell.value;
    assert.equal(cell.valueKind,typeof value==='number'?'number':'error',label);
    if(typeof value==='number'){
      const limit=value===0?1e-12:Math.abs(value)*1e-11;
      assert.ok(Number.isFinite(cell.value)&&Math.abs(cell.value-value)<=limit,label);
    }else assert.equal(cell.value,value,label);
    if((i||j) && read(t,ref).formula.kind==='array')assert.equal(cell.formulaMembership?.masterCell,ref,label);
    return cell.value;
  }));
  if(Array.isArray(target)){
    for(let j=0;j<m[0].length;j++)assert.equal(read(t,at(x+j,y+m.length))?.value??null,null,expr+' lower margin');
    for(let i=0;i<m.length;i++)assert.equal(read(t,at(x+m[0].length,y+i))?.value??null,null,expr+' right margin');
  }
  return Array.isArray(target)?results:results[0][0];
}
for(const strict of [false,true])for(const {name,expr,start,first,change,second,examples} of rows){
  test((strict?'Strict ':'Transitional ')+name,()=>{
    const s=blank(file,options),texts=[[expr,first],...examples];
    const formulas=texts.map(([text,value],i)=>[i?'J'+(1+(i-1)*7):'D1',stored(name,text),value]);
    const record={name,strict,formulas,states:[]};
    try{
      if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
      batch(s,range('A1',[[start,2,true],[2,4,false],[3,6,'3'],[4,8,null],[4,10,null]]),
        range('G1',[['a'],['A'],['a*'],['b'],['a?']]),
        ...texts.map(([text,value],i)=>command(formulas[i][0],text,value)));
      for(const [index,[a,expected]] of [[start,first],[change,second],[start,first]].entries()){
        if(index)s.apply(set('A1',a));
        verify(s,'D1',expected,expr);
        const checks=formulas.map(([ref,text,target],i)=>[ref,text,matrix(i?target:expected)[0][0]]);
        let values;
        const result=round(s,file,options,checks,t=>{
          const state=t.state();
          assert.equal(t.ast().workbook.conformance,strict?'strict':'transitional');
          assert.equal(read(t,'A1').value,a);
          assert.ok(query(t,'precedents','D1').some(p=>p.sheetId===sheet&&p.left===1&&p.top===1));
          assert.ok(query(t,'dependents','A1').some(p=>p.sheetId===sheet&&p.cell==='D1'&&p.direct));
          const actual=formulas.map(([ref,text,target],i)=>{
            if(t!==s)assert.equal(read(t,ref).resultSource,'part-cache',text);
            return verify(t,ref,i?target:expected,text);
          });
          if(values)assert.deepEqual(actual,values);
          else values=actual;
          assert.deepEqual(t.state(),state);
        });
        record.states.push({a,expected,values,outputs:result.outputs.map(({mode,sha256})=>({mode,sha256}))});
      }
      assert.notDeepEqual(record.states[0].values[0],record.states[1].values[0]);
      assert.deepEqual(record.states[0].values,record.states[2].values);
      report.cases.push(record);
    }finally{s.close()}
  });
}

const edges=[
  ['PERMUTATIONA(0,3)',num],['PERMUTATIONA(0,0)',1],
  ['CHISQ.DIST.RT(10000000000,10000000000)',chi],['CHISQ.DIST(10000000000,10000000000,TRUE)',1-chi],
  ['T.DIST(1,10000000000,TRUE)',1-t1],['T.DIST(1,10000000000,FALSE)',.24197072450704482],
  ['T.DIST.RT(1,10000000000)',t1],['T.DIST.2T(1,10000000000)',2*t1],['HYPGEOM.DIST(0,1,0,2,FALSE)',num],
];
test('reopening after diagnostics keeps modern degrees, tails and edge domains',()=>{
  const s=blank(file,options);
  try{
    const calls=[...edges,['CHISQ.INV.RT(.5,1E10)',9999999999.333334],
      ['F.DIST.RT(1,2,1E10)',exp(-5E9*Math.log1p(2E-10))],['F.DIST(1,2,1E10,TRUE)',-Math.expm1(-5E9*Math.log1p(2E-10))],
      ['F.INV(.5,2,1E10)',5E9*Math.expm1(2E-10*Math.LN2)],['F.INV.RT(.5,1E10,2)',2E-10/Math.expm1(2E-10*Math.LN2)],
      ['CHISQ.INV.RT(.5,A1)',9999999999.333334],['F.DIST.RT(1,2,A1)',exp(-5E9*Math.log1p(2E-10))]];
    batch(s,set('A1',1E10),...calls.map(([expr],i)=>formula('D'+(i+1),expr)));
    const mapped=calls.map(([expr,value],i)=>['D'+(i+1),'_xlfn.'+expr,value]);
    round(s,file,options,mapped);
    for(const mode of ['incremental','full']){
      const source=s.state();
      const out=s.compile({mode,inspectCompatibility:true});
      assert.deepEqual(s.state(),source);
      assert.ok(out.report.compatibility.total>0);
      const copy=open(file,out.bytes,options);
      try{
        recalc(copy);
        const stored=mapped.map(([ref,expr,value])=>{
          assert.equal(read(s,ref).formula.text,expr);
          const formula=read(copy,ref).formula.text;
          verify(copy,ref,value,formula);
          assert.equal(formula,expr);
          return {ref,expr,formula,value:read(copy,ref).value};
        });
        report.edges.push({mode,sha256:sha(out.bytes),stored});
      }finally{copy.close()}
    }
  }finally{s.close()}
});
test('MODE.MULT retains its fixed owner and can also resize an explicit dynamic array',()=>{
  const s=blank(file,options), states=[];
  try{
    batch(s,range('A1',[[2],[2],[3],[3],[4],[4]]),
      {...set('D1',null),formula:{kind:'dynamicArray',text:'MODE.MULT(A1:A6)',range:'D1'}});
    for(const [a,expected] of [[2,[[2],[3],[4]]],[1,[[3],[4]]],[2,[[2],[3],[4]]]]){
      if(read(s,'A1').value!==a)s.apply(set('A1',a));
      const result=round(s,file,options,[['D1','_xlfn.MODE.MULT(A1:A6)',expected[0][0]]],t=>{
        assert.equal(read(t,'D1').formula.kind,'dynamicArray');
        verify(t,'D1',expected,'MODE.MULT(A1:A6)');
      });
      states.push({a,expected,outputs:result.outputs.map(({mode,sha256})=>({mode,sha256}))});
    }
    report.modeMult=states;
  }finally{s.close()}
});
if(paired)test('Reference workbook preserves direct entry caches, local recalc keeps imported spellings',()=>{
  const bytes=readFileSync(paired),before=sha(bytes);
  const s=open('external.xlsx',bytes,options);
  try{
    const checks=edges.map(([name,v],i)=>['H'+(i+4),(i===3?'_xlfn.':'')+name,v]);
    const imported=checks.map(([ref,text],i)=>{
      const cell=read(s,ref);
      assert.equal(cell.resultSource,'part-cache');
      assert.equal(cell.formula.text,text);
      assert.equal(cell.formula.kind,i===3?'normal':'dynamicArray');
      assert.equal(cell.value,i===3?.500001880631945:'#NAME?');
      return {ref,text,value:cell.value,kind:cell.valueKind,source:cell.resultSource};
    });
    const result=round(s,'external.xlsx',options,checks,t=>{
      for(const [i,[ref,text,value]] of checks.entries()){
        assert.equal(read(t,ref).formula.kind,i===3?'normal':'dynamicArray');
        verify(t,ref,value,text);
      }
    });
    assert.equal(sha(bytes),before);
    assert.equal(sha(readFileSync(paired)),before);
    report.external={before,imported,local:result};
  }finally{s.close()}
});
after(()=>{
  assert.equal(report.cases.length,208);
  assert.equal(report.edges.length,2);
  assert.equal(report.modeMult.length,3);
  if(paired)assert.ok(report.external);
  writeFileSync(join(output,'report.json'),JSON.stringify(report,null,2)+'\n');
});
