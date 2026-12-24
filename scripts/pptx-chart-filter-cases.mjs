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
export function chartFilterCase(kind){
  const chartType=kind==='horizontal'?'bar':kind;
  const options=kind==='horizontal'?{direction:'bar'}:kind==='bubble'?{bubbleScale:145}:kind==='radar'?{radarStyle:'marker'}:{};
  const series=Array.from({length:4},(_,i)=>({
    name:'Data & '+i,values:[4+i,3+i,8-i,2+i],
    ...(['scatter','bubble'].includes(kind)?{xValues:[1,5,8,10]}:{categories:['A','B','C','D']}),
    ...(kind==='bubble'?{bubbleSizes:[15+i,6+i,2+i,9+i]}:{}),
  }));
  return {chartType,series,...options,title:'Audit '+kind};
}
