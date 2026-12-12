export type PdfTextMarkup = 'Highlight' | 'Underline' | 'StrikeOut' | 'Squiggly';
type Point = { x:number; y:number };

export function pdfTextMarkupQuad(item: Record<string,unknown>, start:number, end:number): Point[] | undefined {
  if (typeof item.text!=='string' || start>=end || !item.text.slice(start,end).trim() || item.writingMode===1) return;
  const width=Number(item.width),height=Number(item.height),x=Number(item.x),y=Number(item.y);
  if (![width,height,x,y].every(Number.isFinite) || width<=0 || height<=0) return;
  const advances=Array.isArray(item.advances) ? item.advances : [];
  const weighted=advances.length && advances.every(entry=>Array.isArray(entry) && typeof entry[0]==='string'
    && Number.isFinite(entry[1]) && entry[1]>=0) && advances.map(entry=>entry[0]).join('')===item.text;
  let from=start/item.text.length,to=end/item.text.length;
  if (weighted) {
    let offset=0,cursor=0,left=0,right=0;
    for (const [glyph,advance] of advances) {
      if (offset+glyph.length<=start) left=cursor+advance;
      if (offset<end) right=cursor+advance;
      offset+=glyph.length;
      cursor+=advance;
    }
    if (cursor>0) { from=left/cursor; to=right/cursor }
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
  return [project(from,.8),project(to,.8),project(from,-.2),project(to,-.2)];
}
