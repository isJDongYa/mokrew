export type PdfTextMarkup = 'Highlight' | 'Underline' | 'StrikeOut' | 'Squiggly';
type Point = { x:number; y:number };

export function pdfTextMarkupQuad(item: Record<string,unknown>, start:number, end:number,
  purpose:'selection'|'annotation'='selection'): Point[] | undefined {
  if (typeof item.text!=='string' || start>=end || !item.text.slice(start,end).trim() || item.writingMode===1) return;
  const width=Number(item.width),height=Number(item.height),x=Number(item.x),y=Number(item.y);
  if (![width,height,x,y].every(Number.isFinite) || width<=0 || height<=0) return;
  const advances=Array.isArray(item.advances) ? item.advances : [];
  const weighted=advances.length && advances.every(entry=>Array.isArray(entry) && typeof entry[0]==='string'
    && Number.isFinite(entry[1]) && entry[1]>=0) && advances.map(entry=>entry[0]).join('')===item.text;
  // Never estimate a partial selection from equal character widths. A
  // missing or inconsistent run must not mark adjacent text in the file.
  if (start<0 || end>item.text.length || !Number.isSafeInteger(start) || !Number.isSafeInteger(end)) return;
  if (!weighted && (start!==0 || end!==item.text.length)) return;
  let from=0,to=1;
  if (weighted) {
    let offset=0,cursor=0,left=0,right=0;
    for (const [glyph,advance] of advances) {
      if (offset+glyph.length<=start) left=cursor+advance;
      if (offset<end) right=cursor+advance;
      offset+=glyph.length;
      cursor+=advance;
    }
    if (!(cursor>0)) return;
    from=left/cursor; to=right/cursor;
  }
  if (from>=to) return;
  const matrix=Array.isArray(item.transform) ? item.transform : [1,0,0,1];
  const a=Number(matrix[0]),b=Number(matrix[1]),c=Number(matrix[2]),d=Number(matrix[3]);
  const along=Math.hypot(a,b),across=Math.hypot(c,d);
  if (!(along>0 && across>0)) return;
  const project=(offset:number, rise:number) => ({
    x:x+offset*width*a/along+rise*height*c/across,
    y:y+offset*width*b/along+rise*height*d/across,
  });
  let top=.8,bottom=-.2;
  // Expand in the run's own basis, so rotated pages retain their glyph
  // boundaries. Extreme font descriptors cannot inflate the stored selection.
  if (purpose==='annotation' && Array.isArray(item.markupBounds)) {
    const [upper,lower]=item.markupBounds;
    if (Number.isFinite(upper) && upper>800 && upper<=1600) top=upper/1000;
    if (Number.isFinite(lower) && lower< -200 && lower>=-800) bottom=lower/1000;
  }
  return [project(from,top),project(to,top),project(from,bottom),project(to,bottom)];
}
// Work in the text run's own coordinate system. Browser bounding boxes
// include empty corners on rotated runs and ignore unequal glyph advances.
export function pdfInsertionGap(item:Record<string,unknown>,point:Point) {
  if (typeof item.text!=='string') return;
  const quad=pdfTextMarkupQuad(item,0,item.text.length);
  if (!quad) return;
  const [a,b,c]=quad as [Point,Point,Point,Point];
  const dx=b.x-a.x,dy=b.y-a.y,ux=c.x-a.x,uy=c.y-a.y;
  const det=dx*uy-dy*ux;
  if (Math.abs(det)<1e-7) return;
  const x=point.x-a.x,y=point.y-a.y;
  const along=(x*uy-y*ux)/det,across=(dx*y-dy*x)/det;
  const width=Math.hypot(dx,dy),height=Math.hypot(ux,uy);
  if (across<-.25 || across>1.25 || along*width< -height*.6 || (along-1)*width>height*.6) return;
  const glyphs=Array.isArray(item.advances) && item.advances.every(a=>Array.isArray(a) && Number.isFinite(a[1]) && a[1]>=0)
    && item.advances.map(a=>a[0]).join('')===item.text ? item.advances.map(a=>a[1] as number)
    : [...new Intl.Segmenter(undefined,{granularity:'grapheme'}).segment(item.text)].map(()=>1);
  const total=glyphs.reduce((acc,n)=>acc+n,0);
  if (!total) return;
  let next=0,closest=0;
  for(const step of glyphs) {
    next+=step;
    if(Math.abs(next/total-along)<Math.abs(closest-along))closest=next/total;
  }
  return {x:a.x+dx*closest+ux*.8,y:a.y+dy*closest+uy*.8,height,
    distance:Math.hypot((closest-along)*width,(across-.5)*height)};
}
