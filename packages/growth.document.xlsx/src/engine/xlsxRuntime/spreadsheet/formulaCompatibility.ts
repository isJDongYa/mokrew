import { parseXlsxCellReference } from './cellReference.js';
import { parseXlsxFormula, serializeXlsxFormula, visitXlsxFormula } from './formulaLanguage.js';

// This is an observed input profile. Absence from it does not certify a function.
// No provider lookup, lexical search and replace, or stored result substitution.
import { formulaProfile } from './formulaProfile.js';
export { formulaProfile } from './formulaProfile.js';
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
export function formulaPolicy(name:string){
  const risk=unresolved.has(name)?'unrecognized-name':distinctions.get(name);
  if(!risk)return;
  const mapping=alias.get(name);
  return {profile:formulaProfile,risk,defaultAction:'preserve',...(mapping&&{copyAlias:mapping[0],arity:mapping[1]})};
}

type Node={kind:string;start?:Node;end?:Node;name?:string;operand?:Node;operator?:string;value?:number|boolean|string;reference?:string;code?:string;namespace?:string;arguments?:Node[];rows?:Node[][]};
type Analysis={issues:Finding[];unparsed?:boolean;proposal?:string;branches?:{source:string;replacement:string}[]};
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
    // An alternate ZTEST implementation approximates 1-Phi with a large loss in the right tail.
    // ERFC avoids the subtraction and retains both the data and sigma.
    const data=serializeXlsxFormula(args[0]!);
    const sigma=arity===2?'STDEV('+data+')':literal(2);
    const z='(AVERAGE('+data+')-'+literal(1)+')*SQRT(COUNT('+data+')/2)/'+sigma;
    return expr('ERFC('+z+')/2');
  }
  if(name==='F.DIST'&&arity===4&&bool(3)===true&&x!==undefined&&b!<1e10&&c!<1e10)
    return expr('1-FDIST('+args.slice(0,3).map(v=>serializeXlsxFormula(v)).join(',')+')');
  if(name==='F.INV'&&arity===3&&allNumbers&&x!>=1e-5&&x!<1&&b!<1e10&&c!<1e10)return expr('FINV(1-'+literal(0)+','+b+','+c+')');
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
      b!==undefined&&c!==undefined&&c>0&&c<1&&bool(3)!==undefined){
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

// These expressions are used only by the explicit compatible-copy target.
// Preserve the original calls outside the exact, bounded domains below.
type FormulaLookup=(reference:string)=>string|undefined;
const quote=(text:string)=>'"'+text.replaceAll('"','""')+'"';
const callText=(node:Node)=>serializeXlsxFormula(node) as string;
const expression=(text:string)=>parseXlsxFormula(text) as Node;

function xmlLeaf(args:Node[]){
  const [a,b]=args;
  if(args.length!==2||a?.kind!=='text'||b?.kind!=='text')return;
  const xml=String(a.value),path=String(b.value);
  // One literal chain, no attributes, entities, namespaces or repetition.
  // FIND and MID re-read the XML in the exported formula. Never embed
  // an evaluated XPath result or turn text that looks numeric into text.
  if(xml.length>200 || !/^\/[A-Za-z_][\w.-]*(?:\/[A-Za-z_][\w.-]*){0,7}$/u.test(path))return;
  const pieces=path.slice(1).split('/');
  if(new Set(pieces).size!==pieces.length)return;
  const open=pieces.map(p=>'<'+p+'>').join('');
  const close=pieces.slice().reverse().map(p=>'</'+p+'>').join('');
  if(!xml.startsWith(open)||!xml.endsWith(close))return;
  const leaf=xml.slice(open.length,-close.length);
  if(!/^[+\-]?\d{1,14}$/u.test(leaf) && !/^[A-Za-z][A-Za-z0-9 ._-]{0,63}$/u.test(leaf))return;
  const tag=pieces.at(-1)!,raw=quote(xml),begin='FIND('+quote('<'+tag+'>')+','+raw+')+'+(tag.length+2);
  const end='FIND('+quote('</'+tag+'>')+','+raw+')';
  const mid='MID('+raw+','+begin+','+end+'-('+begin+'))';
  return expression(/^[+\-\d]/u.test(leaf)?'VALUE('+mid+')':mid);
}

function exactForecast(name:string,args:Node[]){
  const period=name==='FORECAST.ETS.SEASONALITY',stat=name==='FORECAST.ETS.STAT';
  const interval=name==='FORECAST.ETS.CONFINT',start=period||stat?0:1;
  if(![period?2:3,...(interval?[4]:[])].includes(args.length))return;
  const values=args[start]!,times=args[start+1]!;
  if(!values?.rows||!times?.rows || values.rows.length!==times.rows.length||
      values.rows.length<3||values.rows.length>32)return;
  const series=(v:Node)=>v.rows!.map(row=>row.length===1?numeric(row[0]):undefined);
  const y=series(values),x=series(times);
  if([...y,...x].some(v=>v===undefined||!Number.isSafeInteger(v)||Math.abs(v)>1e5))return;
  const step=x[1]!-x[0]!,slope=y[1]!-y[0]!;
  // Strictly regular, non-calendar grid. Every measurement is present.
  if(step<1||step>27||!x.every((v,i)=>v===x[0]!+step*i))return;
  const linear=y.every((v,i)=>v===y[0]!+slope*i);
  const data=callText(values),axis=callText(times);
  if(period){
    if(linear)return expression('IF(STEYX('+data+','+axis+')=0,0,NA())');
    // A two-cycle has perfect lag-2 correlation of the first differences.
    // MATCH finds the first recurrence, using the actual series.
    if(y.length<4||y[0]===y[1]||!y.every((v,i)=>v===y[i%2]))return;
    return expression('MATCH(INDEX('+data+',1,1),{'+y.slice(1).join(';')+'},0)');
  }
  if(!linear)return;
  const error='STEYX('+data+','+axis+')';
  if(stat){
    const metric=numeric(args[2]);
    if(!Number.isInteger(metric)||metric!<1||metric!>8)return;
    // No residuals: the bounded solver keeps its initial gains, all
    // error measures are zero, and metric 8 is the observed time step.
    const delta='INDEX('+axis+',2,1)-INDEX('+axis+',1,1)';
    return expression('IF('+error+'=0,CHOOSE('+metric+',1/2,1/4,0,0,0,0,0,'+delta+'),NA())');
  }
  const target=numeric(args[0]);
  if(target===undefined||!Number.isSafeInteger(target)||target<x.at(-1)!||target>1e6)return;
  if(interval){
    const level=args.length===3 ? 0.95 : numeric(args[3]);
    if(level===undefined||level<=0||level>=1||target!==x.at(-1)!+step)return;
    // At horizon one the variance multiplier is exactly 1. Correct for
    // the different residual denominators of STEYX and the local smoother.
    return expression('NORMSINV((1+'+level+')/2)*'+error+'*SQRT((COUNT('+axis+')-2)/(COUNT('+axis+')-1))');
  }
  return expression('IF('+error+'=0,FORECAST('+target+','+data+','+axis+'),NA())');
}

function literalProper(args:Node[]){
  if(args.length!==1||args[0]?.kind!=='text')return;
  const s=String(args[0].value);
  // A bounded set of Latin letters left untouched by this External build.
  // Process from right to left so expanding ß does not shift later edits.
  if(s.length>128||!/[À-ÖØ-öø-ÿ]/u.test(s)||/[^ -~À-ÖØ-öø-ÿ]/u.test(s))return;
  // Replace only inside the PROPER argument first. This keeps its input
  // length stable even on hosts where the initial ß already expands to SS.
  let arg=quote(s),count=0;
  for(let i=0;i<s.length;i++)if(s.charCodeAt(i)>127)
    arg='REPLACE('+arg+','+(i+1)+',1,"a")';
  let text='PROPER('+arg+')';
  for(let i=s.length-1;i>=0;i--){
    const ch=s[i]!;
    if(ch.charCodeAt(0)<128)continue;
    if(++count>12)return;
    const target=i>0&&/\p{L}/u.test(s[i-1]!)?ch.toLowerCase():ch.toUpperCase();
    text='REPLACE('+text+','+(i+1)+',1,'+quote(target)+')';
  }
  return expression(text);
}

// This profile is evidenced for SEQUENCE literal anchors only. Do not
// generalize it to arbitrary dynamic arrays, locale or namespace spelling.
export function arrayFormulaDisplay(source:string){
  if(/^_xlfn\.SEQUENCE\([0-9]+(?:,[0-9]+){0,3}\)$/u.test(source))return '{='+source.slice(6)+'}';
}
function formulaSpelling(node:Node,lookup?:FormulaLookup){
  const args=node.arguments!,ref=args[0];
  if(!lookup || args.length!==1 || ref?.kind!=='reference'||!ref.reference || callText(ref)!==ref.reference)return;
  const source=lookup(ref.reference.replaceAll('$',''));
  if(!source||!arrayFormulaDisplay(source))return;
  // External displays the array spelling, while Mokrew reads stored text.
  // Guard against stripping braces from unrelated formulas after editing.
  const f=callText(node);
  return expression('IF(AND(LEFT('+f+',11)="{=SEQUENCE(",RIGHT('+f+',1)="}"),'+
    'SUBSTITUTE(LEFT('+f+',LEN('+f+')-1),"{=SEQUENCE(","=_xlfn.SEQUENCE("),'+f+')');
}

function replaceCall(node:Node,locale?:string,lookup?:FormulaLookup):Node|undefined {
  const name=node.name!,args=node.arguments!;
  if(name==='RANK.EQ'||name==='RANK.AVG')return rank(node);
  if(name==='FILTERXML')return xmlLeaf(args);
  if(name==='PROPER')return literalProper(args);
  if(name==='FORMULATEXT')return formulaSpelling(node,lookup);
  if(['FORECAST.ETS','FORECAST.ETS.STAT','FORECAST.ETS.CONFINT','FORECAST.ETS.SEASONALITY'].includes(name))return exactForecast(name,args);
  if(name==='IMSQRT'&&args.length===1){
    const real=numeric(args[0]);
    if(real!==undefined&&real<0&&real>=-1e12&&Number.isSafeInteger(Math.sqrt(-real)))
      return expression('COMPLEX(0,SQRT(-('+callText(args[0]!)+')),"i")');
  }
  if(name==='RMB'&&locale==='zh-CN'&&args.length>=1&&args.length<=2&&args.every(a=>a.kind==='number'||a.kind==='unary'))
    return {...node,name:'DOLLAR',namespace:undefined};
  // Old BETA.INV rejects 1. Never substitute it unconditionally.
  const alternative=legacy(node);
  if(alternative)return alternative;
  // The legacy names have stricter bounds. A reference could cross one on edit.
  if ((name==='CHISQ.INV.RT'||name==='F.DIST.RT'||name==='F.INV.RT') && (numeric(args[1])??Infinity)>=1e10) return;
  if (name==='F.DIST.RT' && (numeric(args[2])??Infinity)>=1e10) return;
  const mapping=alias.get(name);
  if(!mapping||mapping[1]!==args.length||args.some(a=>['missing','invoke','spill'].includes(a.kind)||
    a.kind==='array'&&!constantList(a)))return;
  return {...node,name:mapping[0],namespace:undefined};
}

// An external editor can show @ in the formula bar but save only the range. Only a
// standalone, ordered local A1 range has an unambiguous INDEX equivalent.
// Preserve the row/column context and all absolute markers for later edits.
function explicitIntersection(node:Node,shadowed?:ReadonlySet<string>){
  const range=node.kind==='unary' && node.operator==='@' ? node.operand :
    node.kind==='call' && node.name==='SINGLE' && node.arguments?.length===1 ? node.arguments[0] : undefined;
  if(range?.kind!=='range')return;
  const issue:Finding={name:'SINGLE',risk:'implicit-intersection',severity:'critical',
    prefix:node.namespace??node.operator??'',argumentKinds:['range']};
  const info={issues:[issue]};
  if(['SINGLE','IF','AND','ROW','COLUMN','INDEX'].some(name=>shadowed?.has(name)))return info;
  const a=range.start?.reference,b=range.end?.reference;
  if(!a || !b || callText(range)!==a+':'+b)return info;
  try {
    const first=parseXlsxCellReference(a.replaceAll('$','')),last=parseXlsxCellReference(b.replaceAll('$',''));
    if(first.row>last.row || first.column>last.column)return info;
    const bounds:string[]=[];
    function offset(axis:string,multiple:boolean) {
      if(!multiple)return '1';
      bounds.push(axis+'()>='+axis+'('+a+')',axis+'()<='+axis+'('+b+')');
      return axis+'()-'+axis+'('+a+')+1';
    }
    const row=offset('ROW',first.row!==last.row),column=offset('COLUMN',first.column!==last.column);
    const value='INDEX('+a+':'+b+','+row+','+column+')';
    const proposal=bounds.length?'IF(AND('+bounds.join(',')+'),'+value+',#VALUE!)':value;
    return {...info,proposal};
  }catch{return info;}
}

export function analyzeFormulaCompatibility(text:string,locale?:string,shadowed?:ReadonlySet<string>,lookup?:FormulaLookup):Analysis {
  const issues:Finding[]=[];
  let ast:Node;
  try { ast=parseXlsxFormula(text) as Node; }
  catch { return {issues,unparsed:true}; }
  const intersection=explicitIntersection(ast,shadowed);
  if(intersection)return intersection;
  if(ast.kind==='range')return {issues:[{name:'SINGLE',risk:'bare-range',severity:'warning',
    prefix:'',argumentKinds:['range']}]};
  let sensitive=false;
  visitXlsxFormula(ast,(node:Node)=>{
    if(node.kind==='error'&&node.code==='#FIELD!'){
      issues.push({name:'#FIELD!',risk:'formula-loss',severity:'critical',prefix:'',argumentKinds:[]});
      sensitive=true;
    }
    if(node.kind==='invoke'||node.kind==='name')sensitive=true;
    if(node.kind!=='call'||!node.name)return true;
    const name=node.name;
    if(['LET','LAMBDA','INDIRECT'].includes(name))sensitive=true;
    if(name==='FORMULATEXT' && !formulaSpelling(node,lookup))sensitive=true;
    const policy=formulaPolicy(name);
    if(!policy)return true;
    const risk=policy.risk==='rank'?(node.arguments?.[1]?.kind==='array'?'formula-loss':'rank-reference'):policy.risk;
    issues.push({name,risk,severity:risk==='formula-loss'?'critical':risk==='rank-reference'?'info':'warning',
      prefix:node.namespace??'',argumentKinds:(node.arguments??[]).map(v=>v.kind)});
    return true;
  });
  if(!issues.length||sensitive)return {issues};
  const branches:{source:string;replacement:string}[]=[];
  let changed=false;
  // Only walk plain call arguments and grouping-safe IF branches. Avoid
  // reserializing operators, external names or expression-valued callees.
  function rewrite(node:Node,insideIf=false):Node{
    if(node.kind!=='call'||!node.name||!node.arguments)return node;
    if(shadowed?.has(node.name))return node;
    const next=replaceCall(node,locale,lookup);
    if(next && (!next.name || !shadowed?.has(next.name))){
      let conflict=false;
      if(shadowed?.size)visitXlsxFormula(next,(n:Node)=>{if(n.name&&shadowed.has(n.name))conflict=true;return true;});
      if(conflict)return node;
      if(insideIf)branches.push({source:callText(node),replacement:callText(next)});
      changed=true;
      return next;
    }
    if(node.name!=='IF')return node;
    return {...node,arguments:node.arguments.map(child=>rewrite(child,true))};
  }
  let next:Node;
  try { next=rewrite(ast); } catch { return {issues}; }
  if(!changed)return {issues};
  const proposal=serializeXlsxFormula(next) as string;
  if(proposal.length>8192)return {issues};
  return {issues,proposal,...(branches.length?{branches}:{})};
}
