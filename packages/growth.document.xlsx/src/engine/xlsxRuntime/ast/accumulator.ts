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
import { itemAt } from '@mokrew/contracts/field-values';
// An expansion stores the rounding residue separately. This permits another
// window (or a cached block) to cancel its high component without losing it.
export class NumericSum {
  private readonly partials:number[]=[];
  add(value:number) {
    let out=0;
    for (let i=0; i<this.partials.length; i++) {
      let small=itemAt(this.partials, i);
      if (Math.abs(small)>Math.abs(value)) [value,small]=[small,value];
      const high=value+small;
      const low=small-(high-value);
      if (low!==0) this.partials[out++]=low;
      value=high;
    }
    this.partials.length=out;
    this.partials.push(value);
  }
  components() { return this.partials.slice() }
  total() { return this.partials.reduce((a,b)=>a+b,0) }
}
export function sumNumbers(values:readonly number[]) {
  const sum=new NumericSum();
  for(const value of values) sum.add(value);
  return sum.total();
}
