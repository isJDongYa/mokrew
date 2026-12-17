/** One-based offsets after Unicode code points. Identical for preview and commit. */
export function fixedWidthColumns(breaks:unknown):(source:string)=>string[] {
  if(!Array.isArray(breaks)||breaks.length>16383||breaks.some((n,i)=>
    !Number.isInteger(n)||n<=0||n>32767||i>0&&n<=breaks[i-1])){
    throw new RangeError('Specify unique, increasing column breaks from 1 to 32767');
  }
  return source=>{
    const glyphs=Array.from(source);
    return [...breaks,undefined].map((end,i)=>glyphs.slice(i===0?0:breaks[i-1],end).join(''));
  };
}
