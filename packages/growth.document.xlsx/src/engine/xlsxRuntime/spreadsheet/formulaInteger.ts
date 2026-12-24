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
// Keep bit strings as integers throughout. JS bitwise operators on numbers
// would truncate the high 16 bits of a valid 48-bit worksheet operand.
export const integerFunctions=new Set(['ARABIC','BASE','DECIMAL','BITAND','BITOR','BITXOR','BITLSHIFT','BITRSHIFT',
  'CEILING.MATH','FLOOR.MATH','CEILING.PRECISE','FLOOR.PRECISE']);
export function integerFunction(name:string,args:(number|undefined)[],input:string):string|number {
  const bad='#VALUE!', range='#NUM!';
  const a=args[0], b=args[1], c=args[2];
  if(name==='ARABIC'){
    if(args.length!==1)return bad;
    const word=input.trim().toUpperCase();
    if(!/^(?:-?[IVXLCDM]+)?$/u.test(word)||input.length>255)return bad;
    const roman:Record<string,number>={I:1,V:5,X:10,L:50,C:100,D:500,M:1000};
    let total=0, previous=0;
    for(const ch of [...word].reverse()){
      if(ch==='-')return -total;
      const n=roman[ch];
      if (n===undefined) return bad;
      total+=n<previous?-n:n;
      previous=n;
    }
    return total;
  }
  if(name==='BASE'||name==='DECIMAL'){
    if(args.length<2||args.length>(name==='BASE'?3:2)||b===undefined)return bad;
    const radix=Math.trunc(b);
    if(radix<2||radix>36)return range;
    if(name==='DECIMAL'){
      const word=input.trim().toUpperCase();
      if(!word||input.length>255||!/^[A-Z0-9]+$/u.test(word)||![...word].every(ch=>parseInt(ch,36)<radix))return range;
      const n=parseInt(word,radix);
      return Number.isFinite(n)?n:range;
    }
    if(a===undefined||args.length===3&&c===undefined)return bad;
    const width=Math.trunc(c??0);
    if(a<0||a>=2**53||width<0||width>255)return range;
    return Math.trunc(a).toString(radix).toUpperCase().padStart(width,'0');
  }
  if(name.startsWith('BIT')){
    if(args.length!==2||a===undefined||b===undefined)return bad;
    const max=2**48-1;
    if(!Number.isInteger(a)||a<0||a>max)return range;
    const x=BigInt(a);
    if(name.endsWith('SHIFT')){
      if(!Number.isInteger(b)||Math.abs(b)>53)return range;
      const shift=BigInt(b);
      const value=name==='BITLSHIFT'?x<<shift:x>>shift;
      return value>max?range:Number(value);
    }
    if(!Number.isInteger(b)||b<0||b>max)return range;
    const y=BigInt(b);
    return Number(name==='BITAND'?x&y:name==='BITOR'?x|y:x^y);
  }
  if(!args.length||args.length>(name.endsWith('MATH')?3:2)||a===undefined||args.includes(undefined))return bad;
  const step=Math.abs(b??1);
  if(!step)return 0;
  const ceil=name.startsWith('CEILING')!==(a<0 && !!c);
  return multipleOfStep(a,step,ceil);
}

// A decimal integer quotient can be one ulp above or below its exact value
// (0.14 / 0.01 for example). Do not round a second time at that boundary.
export function multipleOfStep(a:number,step:number,ceil:boolean) {
  if(!a||!step)return 0;
  const quotient=a/step;
  if(!Number.isFinite(quotient))return a;
  const near=Math.round(quotient);
  const units=Math.abs(quotient-near)<=Math.abs(quotient)*Number.EPSILON*2 ? near :
    (ceil?Math.ceil:Math.floor)(quotient);
  return units*step||0;
}
