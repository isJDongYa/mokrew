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
type Extent = { x:number; y:number; width:number; height:number };
type Command = { type:string; x?:number; y?:number; matrix?:ArrayLike<number>; glyphs?:ArrayLike<number> };

// Moving the clip through a diagonal changes how a canvas path is flattened
// and how fractional coverage is rounded. Axis-aligned image pages can still
// draw directly into a tile without a second surface.
function needsContinuousCoverage(commands:readonly Command[]) {
  let x:number|undefined, y:number|undefined;
  for (const op of commands) {
    switch (op.type) {
      case 'transform':
        if (op.matrix && (op.matrix[1] || op.matrix[2])) return true;
        break;
      case 'lineTo':
        if (x!==op.x && y!==op.y) return true;
        x=op.x; y=op.y;
        break;
      case 'moveTo':
        x=op.x; y=op.y;
        break;
      case 'showGlyphRun': {
        const run=op.glyphs;
        // Each entry stores a glyph index followed by a six-value matrix.
        if (run) for (let i=0;i+6<run.length;i+=7) {
          if (run[i+2] || run[i+3]) return true;
        }
        break;
      }
      case 'curveTo':
      case 'beginTransparencyGroup':
      case 'setSoftMask':
        return true;
    }
  }
  return false;
}

export function pdfTileReplayBounds(commands:readonly Command[], bitmap:Pick<Extent,'width'|'height'>, tile:Extent):Extent {
  const {width,height}=bitmap;
  if (tile.width===width && tile.height===height || !needsContinuousCoverage(commands)) return tile;
  // Use a common device origin for pages inside the ordinary single-surface
  // budget. Never grow a huge zoomed page to full size just to read a tile.
  const maxAxis=4096, maxPixels=8_388_608;
  if (width<=maxAxis && height<=maxAxis && width*height<=maxPixels) return {x:0,y:0,width,height};
  // Keep the device clip away from the delivered edge on larger viewports.
  // Spend spare space on the longest strokes, keeping the enlarged surface
  // within the same budget even when both dimensions are near their maxima.
  const margin=Math.min(1024,Math.floor((maxAxis-Math.max(tile.width,tile.height))/2),
    Math.floor((Math.sqrt((tile.width-tile.height)**2+4*maxPixels)-tile.width-tile.height)/4));
  if (margin<=0) return tile;
  const x=Math.max(0,tile.x-margin),y=Math.max(0,tile.y-margin);
  const right=Math.min(width,tile.x+tile.width+margin),bottom=Math.min(height,tile.y+tile.height+margin);
  return {x,y,width:right-x,height:bottom-y};
}
