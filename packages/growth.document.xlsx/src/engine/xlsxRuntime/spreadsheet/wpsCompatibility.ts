import { parseXlsxFormula, serializeXlsxFormula, visitXlsxFormula } from './formulaLanguage.js';

// This is an observed input profile. Absence from it does not certify a function.
// No provider lookup, lexical search and replace, or stored result substitution.
export const wpsProfile='macOS-12.1.29182-zh-CN';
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
const alias=new Map<string,[string,number]>([
  ['CHISQ.DIST.RT',['CHIDIST',2]],['CHISQ.INV.RT',['CHIINV',2]],['CHISQ.TEST',['CHITEST',2]],
  ['CONFIDENCE.NORM',['CONFIDENCE',3]],['ERFC.PRECISE',['ERFC',1]],['ERF.PRECISE',['ERF',1]],
  ['EXPON.DIST',['EXPONDIST',3]],['F.DIST.RT',['FDIST',3]],['F.INV.RT',['FINV',3]],
  ['F.TEST',['FTEST',2]],['FORECAST.LINEAR',['FORECAST',3]],['GAMMA.DIST',['GAMMADIST',4]],
  ['GAMMA.INV',['GAMMAINV',3]],['LOGNORM.INV',['LOGINV',3]],['POISSON.DIST',['POISSON',3]],
  ['QUARTILE.INC',['QUARTILE',2]],['T.INV.2T',['TINV',2]],['WEIBULL.DIST',['WEIBULL',4]]
]);
export function wpsPolicy(name:string){
  const risk=unresolved.has(name)?'unrecognized-name':distinctions.get(name);
  if(!risk)return;
  const mapping=alias.get(name);
  return {profile:wpsProfile,risk,defaultAction:'preserve',...(mapping&&{copyAlias:mapping[0],arity:mapping[1]})};
}

type Node={kind:string;name?:string;operand?:Node;operator?:string;value?:number|boolean;namespace?:string;arguments?:Node[];rows?:Node[][]};
type Finding={name:string;risk:string;argumentKinds:string[];prefix:string;severity:string};
function rank(node:Node):Node|undefined {
  const args=node.arguments!;
  const [target,list,direction]=args;
  const entries=list?.rows?.flat();
  if(!entries?.length||entries.length>64||!target||args.length>3||
    ![target,...entries].every(v=>Number.isSafeInteger(numeric(v))&&Math.abs(numeric(v)!)<=1e12)||
    (direction && (direction.kind!=='number'||![0,1].includes(Number(direction.value)))))return;
  const x=numeric(target)!;
  const sum=(op:string)=>entries.map(v=>'IF('+numeric(v)+op+x+',1,0)').join('+');
  const equal='('+sum('=')+')';
  // Keep the rank as an editable expression. This form is used only for
  // bounded integer literals. Do not duplicate volatile calls or references.
  const adjustment=node.name==='RANK.AVG'?'+('+equal+'-1)/2':'';
  return parseXlsxFormula('IF('+equal+'=0,NA(),1+'+sum(direction?.value?'<':'>')+adjustment+')') as Node;
}


// A conversion may consume literal parameters only inside the indicated
// domain. In particular these transforms must not discard a dynamic boolean,
// repeat a volatile expression, or confuse right tails with density functions.
function numeric(v?:Node):number|undefined {
  if(v?.kind==='number'&&Number.isFinite(v.value))return Number(v.value);
  if(v?.kind==='unary'&&v.operand?.kind==='number'&&v.operator==='-')return -Number(v.operand.value);
  return;
}
function constantList(v?:Node){
  const values=v?.rows?.flat();
  return values?.length&&values.length<=128&&values.every(x=>numeric(x)!==undefined)?values:undefined;
}
function legacy(node:Node):Node|undefined{
  const args=node.arguments!,name=node.name!;
  const rename=(name:string,parameters=args):Node=>({...node,name,namespace:undefined,arguments:parameters});
  const arity=args.length;
  const [x,b,c]=args.map(numeric);
  const allNumbers=args.every(v=>numeric(v)!==undefined);
  const bool=(i:number)=>args[i]?.kind==='boolean'?args[i]?.value:undefined;
  const expr=(text:string)=>parseXlsxFormula(text) as Node;
  const simple=(a:Node)=>numeric(a)!==undefined || a.kind==='reference'||a.kind==='range'||!!constantList(a);
  const literal=(i:number)=>'('+serializeXlsxFormula(args[i]!)+')';
  if(name==='AGGREGATE'&&arity===3&&x===13&&b===0){
    const list=constantList(args[2]);
    if(list)return rename('MODE',list);
  }
  if(name==='MAXA'&&arity===1&&args[0]?.kind==='array'){
    const list=args[0].rows!.flat();
    if(list.length<=64&&list.every(v=>['text','number','boolean'].includes(v.kind))){
      return rename('MAX',list.map(v=>v.kind==='text'?expr('IF(ISTEXT('+serializeXlsxFormula(v)+'),0,NA())'):
        v.kind==='boolean'?expr('IF('+serializeXlsxFormula(v)+',1,0)'):v));
    }
  }
  if((name==='SUM'||name==='INDEX') && args[0]?.kind==='call'){
    const child=args[0],parts=child.arguments!;
    if(child.name==='TRANSPOSE'&&parts.length===1&&parts[0]?.kind==='range'){
      if(name==='INDEX'&&arity===3&&b!==undefined&&c!==undefined&&b>0&&c>0)
        return rename(name,[parts[0],args[2]!,args[1]!]);
      if(name==='SUM'&&arity===1)return rename(name,parts);
    }
    const size=numeric(parts[0]);
    if(child.name==='MUNIT'&&parts.length===1&&size&&Number.isInteger(size)&&size>0&&size<=64){
      if(name==='INDEX'&&arity===3&&b&&c&&b>0&&c>0&&b<=size&&c<=size&&Number.isInteger(b)&&Number.isInteger(c))
        return expr('IF(AND('+literal(1)+'<='+size+','+literal(2)+'<='+size+'),IF('+literal(1)+'='+literal(2)+',1,0),NA())');
    }
  }
  if(name==='BETA.DIST'&&arity>=4&&arity<=6&&bool(3)===true)
    return rename('BETADIST',[...args.slice(0,3),...args.slice(4)]);
  if(name==='BETA.INV'&&arity>=3&&arity<=5&&x!==undefined&&x>0&&x<1)return rename('BETAINV');
  if(name==='LOGNORM.DIST'&&arity===4&&bool(3)===true)return rename('LOGNORMDIST',args.slice(0,3));
  if(name==='HYPGEOM.DIST'&&arity===5&&bool(4)===false)return rename('HYPGEOMDIST',args.slice(0,4));
  if(name==='MODE.SNGL'&&arity===1&&simple(args[0]!))return rename('MODE');
  if((name==='Z.TEST'||name==='ZTEST')&&(arity===2||arity===3)&&b!==undefined&&
     (arity===2||c!==undefined&&c>0)&&(args[0]?.kind==='range'||constantList(args[0]))){
    // WPS ZTEST approximates 1-Phi with a large loss in the right tail.
    // ERFC avoids the subtraction and retains both the data and sigma.
    const data=serializeXlsxFormula(args[0]!);
    const sigma=arity===2?'STDEV('+data+')':literal(2);
    const z='(AVERAGE('+data+')-'+literal(1)+')*SQRT(COUNT('+data+')/2)/'+sigma;
    return expr('ERFC('+z+')/2');
  }
  if(name==='F.DIST'&&arity===4&&bool(3)===true&&args.slice(0,3).every(v=>numeric(v)!==undefined))
    return expr('1-FDIST('+args.slice(0,3).map(v=>serializeXlsxFormula(v)).join(',')+')');
  if(name==='F.INV'&&arity===3&&allNumbers&&x!>=1e-5&&x!<1)return expr('FINV(1-'+literal(0)+','+b+','+c+')');
  if(name==='T.DIST'&&arity===3&&bool(2)===true&&x!==undefined&&b!==undefined)
    return expr((x<0?'':'1-')+'TDIST(ABS('+literal(0)+'),'+b+',1)');
  if(name==='T.DIST.RT'&&arity===2&&allNumbers)
    return expr((x!<0?'1-':'')+'TDIST(ABS('+literal(0)+'),'+b+',1)');
  if(name==='T.DIST.2T'&&arity===2&&allNumbers&&x!>=0)return expr('TDIST('+x+','+b+',2)');
  if(name==='T.INV'&&arity===2&&allNumbers&&x!>0&&x!<1)
    return expr((x!<.5?'-':'')+'TINV(2*MIN('+x+',1-'+x+'),'+b+')');
  if(name==='CONFIDENCE.T'&&arity===3&&allNumbers&&c!>=2&&Number.isInteger(c)&&b!>0)
    return expr('TINV('+x+','+c+'-1)*'+b+'/SQRT('+c+')');
  if(name==='NEGBINOM.DIST'&&arity===4&&x!==undefined&&Number.isInteger(x)&&x>=0&&x<=32&&
      b!==undefined&&c!==undefined&&bool(3)!==undefined){
    if(!bool(3))return rename('NEGBINOMDIST',args.slice(0,3));
    return expr(Array.from({length:x+1},(_,i)=>'NEGBINOMDIST('+i+','+b+','+c+')').join('+'));
  }
  if(name==='SKEW.P'&&arity===1){
    const list=constantList(args[0]);
    if(list&&list.length>2&&list.every(v=>Math.abs(numeric(v)!)<1e6))
      return expr('SKEW('+literal(0)+')*(COUNT('+literal(0)+')-2)/SQRT(COUNT('+literal(0)+')*(COUNT('+literal(0)+')-1))');
  }
  if(name==='QUARTILE.EXC'&&arity===2&&b!==undefined&&b===2&&constantList(args[0]))return rename('MEDIAN',args.slice(0,1));
  if(['INTRATE','RECEIVED','PRICEDISC','YIELDDISC','YIELDMAT'].includes(name)){
    const yieldMat=name==='YIELDMAT';
    const basis=numeric(args.at(-1));
    if(arity!==(yieldMat?6:5)||(basis!==2&&basis!==3))return;
    const date=(v:Node)=>numeric(v)!==undefined&&Number.isInteger(numeric(v))||
      v.name==='DATE'&&v.arguments?.length===3&&v.arguments.every(x=>Number.isInteger(numeric(x)));
    if(!date(args[0]!)||!date(args[1]!))return;
    const year=basis===2?360:365;
    const days='('+literal(1)+'-'+literal(0)+')';
    if(yieldMat){
      if(!date(args[2]!)||numeric(args[3])===undefined||!(numeric(args[4])!==undefined||
        args[4]?.name==='PRICEMAT'&&args[4]?.arguments?.every(v=>numeric(v)!==undefined)))return;
      const interest='100*'+literal(3)+'/'+year;
      return expr('((100+'+interest+'*('+literal(1)+'-'+literal(2)+'))/('+literal(4)+'+'+interest+
        '*('+literal(0)+'-'+literal(2)+'))-1)*'+year+'/'+days);
    }
    if(c===undefined||numeric(args[3])===undefined)return;
    if(name==='PRICEDISC')return expr(literal(3)+'*(1-'+literal(2)+'*'+days+'/'+year+')');
    if(name==='RECEIVED'){
      if(x!==undefined&&b!==undefined&&(b-x)*numeric(args[3])!>=year)return;
      return expr(literal(2)+'*'+year+'/('+year+'-'+literal(3)+'*'+days+')');
    }
    return expr('('+literal(3)+'-'+literal(2)+')/'+literal(2)+'*'+year+'/'+days);
  }
  if(name.startsWith('TBILL')&&arity===3&&c!==undefined&&c>0&&
      args.slice(0,2).every(v=>Number.isInteger(numeric(v))||v.name==='DATE'&&v.arguments?.length===3&&v.arguments.every(d=>Number.isInteger(numeric(d))))){
    const days='('+literal(1)+'-'+literal(0)+')';
    if(name==='TBILLEQ')return expr('365*'+c+'/(360-'+c+'*'+days+')');
    if(name==='TBILLPRICE')return expr('100*(1-'+c+'*'+days+'/360)');
    if(name==='TBILLYIELD')return expr('(100-'+c+')/'+c+'*360/'+days);
  }
  if(!allNumbers||x===undefined)return;
  if(name==='RATE'&&arity===3&&x>0&&b!<0&&c!>0&&(x*b!+c!)===0)
    return expr('IF('+x+'*'+literal(1)+'+'+c+'=0,0,RATE('+x+','+b+','+c+'))');
  if(name==='ECMA.CEILING'&&arity===2&&b!>0)return rename('CEILING');
  if(['FLOOR.MATH','FLOOR.PRECISE','CEILING.PRECISE','ISO.CEILING'].includes(name)&&arity<=(name==='FLOOR.MATH'?3:2)){
    const step=Math.abs(b??1);
    if(!step)return;
    const up=name.includes('CEILING')||x<0&&!!c;
    return expr((up?'-INT(-':'INT(')+literal(0)+'/'+step+')*'+step);
  }
  if(name==='COMBINA'&&arity===2&&Number.isInteger(x)&&Number.isInteger(b)&&x>0&&b!>=0)
    return expr('COMBIN('+x+'+'+b+'-1,'+b+')');
  if(name==='PERMUTATIONA'&&arity===2&&Number.isInteger(x)&&Number.isInteger(b)&&x>0&&b!>=0)
    return expr(literal(0)+'^'+literal(1));
  if(name==='EFFECT'&&arity===2&&x>1e-5&&Number.isInteger(b)&&b!>0)return expr('(1+'+x+'/'+b+')^'+b+'-1');
  if(name==='NOMINAL'&&arity===2&&x>1e-5&&Number.isInteger(b)&&b!>0)return expr(b+'*((1+'+x+')^(1/'+b+')-1)');
  if(name==='GAMMA'&&arity===1&&x>0&&Number.isInteger(x)&&x<=171)return expr('FACT('+x+'-1)');
  if(name==='GAUSS'&&arity===1&&Math.abs(x)<=6)return expr('ERF('+literal(0)+'/SQRT(2))/2');
  if(name==='PHI'&&arity===1)return expr('EXP(-('+literal(0)+'^2)/2)/SQRT(2*PI())');
}

function replaceCall(node:Node,locale?:string):Node|undefined {
  const name=node.name!,args=node.arguments!;
  if(name==='RANK.EQ'||name==='RANK.AVG')return rank(node);
  if(name==='RMB'&&locale==='zh-CN'&&args.length>=1&&args.length<=2&&args.every(a=>a.kind==='number'||a.kind==='unary'))
    return {...node,name:'DOLLAR',namespace:undefined};
  // Old BETA.INV rejects 1. Never substitute it unconditionally.
  const alternative=legacy(node);
  if(alternative)return alternative;
  const mapping=alias.get(name);
  if(!mapping||mapping[1]!==args.length||args.some(a=>['missing','invoke','spill'].includes(a.kind)||
    a.kind==='array'&&!constantList(a)))return;
  return {...node,name:mapping[0],namespace:undefined};
}

export function analyzeWpsFormula(text:string,locale?:string,shadowed?:ReadonlySet<string>) {
  const issues:Finding[]=[];
  let ast:Node;
  try { ast=parseXlsxFormula(text) as Node; }
  catch { return {issues,unparsed:true}; }
  let sensitive=false;
  visitXlsxFormula(ast,(node:Node)=>{
    if(node.kind==='invoke'||node.kind==='name')sensitive=true;
    if(node.kind!=='call'||!node.name)return true;
    const name=node.name;
    if(['LET','LAMBDA','FORMULATEXT','INDIRECT'].includes(name))sensitive=true;
    const policy=wpsPolicy(name);
    if(!policy)return true;
    const risk=policy.risk==='rank'?(node.arguments?.[1]?.kind==='array'?'formula-loss':'rank-reference'):policy.risk;
    issues.push({name,risk,severity:risk==='formula-loss'?'critical':risk==='rank-reference'?'info':'warning',
      prefix:node.namespace??'',argumentKinds:(node.arguments??[]).map(v=>v.kind)});
    return true;
  });
  if(!issues.length||sensitive)return {issues};
  let changed=false;
  // Only walk plain call arguments and grouping-safe IF branches. Avoid
  // reserializing operators, external names or expression-valued callees.
  function rewrite(node:Node):Node{
    if(node.kind!=='call'||!node.name||!node.arguments)return node;
    if(shadowed?.has(node.name))return node;
    const next=replaceCall(node,locale);
    if(next && (!next.name || !shadowed?.has(next.name))){
      let conflict=false;
      if(shadowed?.size)visitXlsxFormula(next,(n:Node)=>{if(n.name&&shadowed.has(n.name))conflict=true;return true;});
      if(conflict)return node;
      changed=true;
      return next;
    }
    if(node.name!=='IF')return node;
    return {...node,arguments:node.arguments.map(rewrite)};
  }
  let next:Node;
  try { next=rewrite(ast); } catch { return {issues}; }
  if(!changed)return {issues};
  const proposal=serializeXlsxFormula(next) as string;
  if(proposal.length>8192)return {issues};
  return {issues,proposal};
}
