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
// Limits are per opening. No counters, credentials or signals are retained by
// a frozen model. A caller can tighten the ceilings but cannot raise them.
const maximum={
  inputBytes:1024*1024*1024,
  xrefEntries:2_000_000,
  sections:4096,
  objects:1_000_000,
  decodedBytes:512*1024*1024,
  imagePixels:4_000_000_000,
  timeoutMs:120_000,
} as const;
type Metric=keyof typeof maximum;
function isMetric(key: string): key is Metric {
  return Object.hasOwn(maximum, key);
}
type Options={signal?:Pick<AbortSignal,'throwIfAborted'>;parseLimits?:Partial<Record<Metric,number>>};

export class PdfParseBudget {
  private readonly start=performance.now();
  private readonly limits:Record<Metric,number>={...maximum};
  private readonly spent:Record<Metric,number>={inputBytes:0,xrefEntries:0,sections:0,objects:0,decodedBytes:0,imagePixels:0,timeoutMs:0};
  private readonly signal?:Options['signal'];

  constructor(bytes:number,options:Options={}) {
    this.signal=options.signal;
    for (const [key,n] of Object.entries(options.parseLimits??{})) {
      if (!isMetric(key) || !Number.isSafeInteger(n) || n<1)
        throw new RangeError('PDF 解析预算无效');
      this.limits[key]=Math.min(maximum[key],n);
    }
    this.add('inputBytes',bytes,'input','file');
  }

  private stop(metric:Metric,stage:string,at:string,count:number,cause?:unknown):never {
    const limit=this.limits[metric];
    throw Object.assign(new RangeError(`PDF ${stage} at ${at} exceeds the ${metric} budget (${count} > ${limit})`,{cause}),
      {code:'PDF_PARSE_LIMIT',stage,at,metric,count,limit});
  }

  check(stage:string,at:string) {
    try {this.signal?.throwIfAborted()}
    catch(cause) {
      throw Object.assign(new Error(`PDF ${stage} cancelled at ${at}`,{cause}),{name:'AbortError',code:'PDF_PARSE_CANCELLED',stage,at});
    }
    const elapsed=performance.now()-this.start;
    if(elapsed>this.limits.timeoutMs) this.stop('timeoutMs',stage,at,elapsed);
  }

  add(metric:Exclude<Metric,'timeoutMs'>,n:number,stage:string,at:string) {
    this.check(stage,at);
    const count=this.spent[metric]+n;
    if(!Number.isSafeInteger(count) || count>this.limits[metric]) this.stop(metric,stage,at,count);
    this.spent[metric]=count;
  }

  decode<T extends Uint8Array>(stage:string,at:string,read:(remaining:number)=>T) {
    this.check(stage,at);
    const remaining=this.limits.decodedBytes-this.spent.decodedBytes;
    if(remaining<1) this.stop('decodedBytes',stage,at,this.spent.decodedBytes+1);
    try {
      const bytes=read(remaining);
      this.add('decodedBytes',bytes.byteLength,stage,at);
      return bytes;
    } catch(error) {
      if (error instanceof RangeError && /decoded bytes|output length|buffer larger|output size|(?:Flate|Brotli) stream exceeds the resource budget/iu.test(error.message)
        && !('metric' in error) && remaining<256*1024*1024) this.stop('decodedBytes',stage,at,this.limits.decodedBytes+1,error);
      throw error;
    }
  }
}
