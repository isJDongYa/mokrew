interface Fill {
  path: Path2D;
  bounds: [number,number,number,number];
  rule: CanvasFillRule;
}
export interface PdfGlyphHit { start: number; end: number; fills: Fill[] }

export function pdfHitPath(shape: unknown): Fill | undefined {
  if (!shape || typeof shape !== 'object' || !('points' in shape) || !Array.isArray(shape.points)) return;
  const points=shape.points;
  const path=new Path2D();
  const bounds:[number,number,number,number]=[Infinity,Infinity,-Infinity,-Infinity];
  for (let cursor=0; cursor<points.length;) {
    const code=points[cursor++];
    if (code===3) { path.closePath(); continue; }
    const length=code===0 || code===1 ? 2 : code===2 ? 6 : 0;
    const coords=points.slice(cursor,cursor+length);
    if (!length || coords.length!==length || !coords.every(Number.isFinite)) return;
    for (let index=0; index<coords.length; index+=2) {
      const x=coords[index], y=coords[index+1];
      bounds[0]=Math.min(bounds[0],x); bounds[1]=Math.min(bounds[1],y);
      bounds[2]=Math.max(bounds[2],x); bounds[3]=Math.max(bounds[3],y);
    }
    if (code===0) path.moveTo(coords[0],coords[1]);
    else if (code===1) path.lineTo(coords[0],coords[1]);
    else path.bezierCurveTo(coords[0],coords[1],coords[2],coords[3],coords[4],coords[5]);
    cursor+=length;
  }
  return {path,bounds,rule:'rule' in shape && shape.rule==='evenodd' ? 'evenodd' : 'nonzero'};
}

export function pdfGlyphHitGeometry(value: unknown): PdfGlyphHit[] | undefined {
  if (!Array.isArray(value)) return;
  const glyphs:PdfGlyphHit[]=[];
  for (const item of value) {
    if (!item || !Number.isSafeInteger(item.start) || !Number.isSafeInteger(item.end) || !Array.isArray(item.fills)) return;
    const fills:Fill[]=[];
    for (const shape of item.fills) {
      const fill=pdfHitPath(shape);
      if (!fill) return;
      fills.push(fill);
    }
    glyphs.push({start:item.start,end:item.end,fills});
  }
  return glyphs;
}

function contains([left,bottom,right,top]: Fill['bounds'],x:number,y:number) {
  return x>=left && y>=bottom && x<=right && y<=top;
}

// A miss inside a glyph's contour bounds must stay a miss. Extending the
// selection to the entire slanted strip would turn counters into ink.
export function pdfInGlyphBounds(glyphs:PdfGlyphHit[],x:number,y:number) {
  return glyphs.some(glyph=>glyph.fills.some(fill=>contains(fill.bounds,x,y)));
}

export function pdfGlyphAt(context: CanvasRenderingContext2D, glyphs: PdfGlyphHit[], x: number, y: number): PdfGlyphHit | undefined {
  return glyphs.find(glyph=>glyph.fills.some(({path,bounds,rule})=>contains(bounds,x,y) && context.isPointInPath(path,x,y,rule)));
}
