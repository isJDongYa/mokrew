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
import { isMatrix, isBox } from '@mokrew/contracts/pdf-values';
import type { CanvasEnvironment } from '@mokrew/contracts/environment';
import { deflateSync } from 'node:zlib';

type Canvas = InstanceType<Awaited<ReturnType<CanvasEnvironment['context']>>['Canvas']>;
type Point = [number, number];
type Label = { text: string; defaultAppearance: unknown; repeat: boolean; justify: unknown };

/** Only the user-supplied caption and solid fill enter this image. No source
 * page pixels, text operators, external fonts or annotation streams are copied. */
export function redactionLabelWriter(canvas:Awaited<ReturnType<CanvasEnvironment['context']>>) {
  let totalPixels=0;
  return (polygon:Point[],fill:number[],label:Label)=>{
    const xs=polygon.map(([x])=>x),ys=polygon.map(([,y])=>y);
    const x=Math.min(...xs),y=Math.min(...ys);
    const w=Math.max(...xs)-x,h=Math.max(...ys)-y;
    const width=Math.ceil(w*2),height=Math.ceil(h*2);
    totalPixels+=width*height;
    if(!(w>0&&h>0)||Math.max(width,height)>16000||totalPixels>48_000_000 || label.text.length>4096)
      throw new Error('遮盖说明的绘制范围过大，请减少所选标记或缩短说明。');
    const surface=canvas.createCanvas(width,height);
    const ctx=surface.getContext('2d');
    ctx.fillStyle='rgb('+fill.map(c=>Math.round(c*255)).join(',')+')';
    ctx.fillRect(0,0,width,height);
    paintRedactionLabel(surface,{width:w,height:h},[1,0,0,1,-x,-y],[polygon],label);
    const data=ctx.getImageData(0,0,width,height).data;
    const rgb=Buffer.alloc(width*height*3);
    for(let pixel=0;pixel<width*height;pixel++){
      rgb[3*pixel]=itemAt(data, 4*pixel);
      rgb[3*pixel+1]=itemAt(data, 4*pixel+1);
      rgb[3*pixel+2]=itemAt(data, 4*pixel+2);
    }
    return {width,height,bytes:deflateSync(rgb),matrix:[w,0,0,h,x,y]};
  };
}

function appearance(value: unknown) {
  const source = typeof value === 'string' ? value : '';
  const number = '[+-]?(?:\\d+\\.?\\d*|\\.\\d+)';
  const font = [...source.matchAll(new RegExp('(?:^|\\s)/([^\\s]+)\\s+(' + number + ')\\s+Tf(?=\\s|$)', 'gu'))].at(-1);
  const named = font?.[1] ?? '';
  const family = /^(?:tiro|times)/iu.test(named) ? 'serif' : /^(?:cour|mono)/iu.test(named) ? 'monospace' : 'sans-serif';
  const size = Number(font?.[2]) || 0;
  const color = [...source.matchAll(new RegExp('(?:^|\\s)(' + number + '(?:\\s+' + number + '){0,3})\\s+(g|rg|k)(?=\\s|$)', 'gu'))].at(-1);
  const channels = color?.[1]?.split(/\s+/u).map(value => Math.min(1, Math.max(0, Number(value)))) ?? [];
  let rgb = [0, 0, 0];
  if (color?.[2] === 'g' && channels.length === 1 && channels[0] !== undefined) rgb = Array<number>(3).fill(channels[0]);
  if (color?.[2] === 'rg' && channels.length === 3) rgb = channels;
  if (color?.[2] === 'k' && isBox(channels)) rgb = channels.slice(0, 3).map(channel => 1 - Math.min(1, channel + channels[3]));
  return { family, size, color: 'rgb(' + rgb.map(value => Math.round(value * 255)).join(', ') + ')' };
}

export function paintRedactionLabel(canvas: Canvas, page: { width: number; height: number },
  matrix: readonly number[], polygons: Point[][], label: Label): void {
  if (!isMatrix(matrix)) return;
  const [a, b, c, d, e, f] = matrix;
  const scaleX = canvas.width / page.width;
  const scaleY = canvas.height / page.height;
  const context = canvas.getContext('2d');
  const style = appearance(label.defaultAppearance);
  const text = label.text.slice(0, 4096).split(/\r\n?|\n/u);
  context.save();
  context.setTransform(a * scaleX, -b * scaleY, c * scaleX, -d * scaleY, e * scaleX, canvas.height - f * scaleY);
  context.fillStyle = style.color;
  context.textBaseline = 'middle';
  for (const points of polygons) {
    const left = Math.min(...points.map(([x]) => x));
    const right = Math.max(...points.map(([x]) => x));
    const top = Math.max(...points.map(([, y]) => y));
    const bottom = Math.min(...points.map(([, y]) => y));
    const width = right - left, height = top - bottom;
    if (width <= 0 || height <= 0) continue;
    context.save();
    context.beginPath();
    for (const [index, [x, y]] of points.entries()) {
      if (index === 0) context.moveTo(x, y);
      else context.lineTo(x, y);
    }
    context.closePath();
    context.clip();
    context.translate(left, top);
    context.scale(1, -1);
    const size = style.size > 0 ? style.size : Math.max(1, Math.min(12, height / 1.4 / text.length));
    context.font = size + 'px ' + style.family;
    if (style.size <= 0) {
      const widest = Math.max(1, ...text.map(line => context.measureText(line).width));
      context.font = Math.max(1, size * Math.min(1, Math.max(1, width - 4) / widest)) + 'px ' + style.family;
    }
    const lineHeight = (Number.parseFloat(context.font) || size) * 1.25;
    if (label.repeat) {
      context.textAlign = 'left';
      const words = text.join(' ').trim();
      const step = Math.max(lineHeight, context.measureText(words + '   ').width);
      for (let row = 0; row < Math.min(256, Math.ceil(height / lineHeight)); row += 1) {
        for (let column = 0; column < Math.min(256, Math.ceil(width / step)); column += 1) {
          context.fillText(words, column * step + 2, (row + .5) * lineHeight);
        }
      }
    } else {
      context.textAlign = label.justify === 1 ? 'center' : label.justify === 2 ? 'right' : 'left';
      const x = label.justify === 1 ? width / 2 : label.justify === 2 ? width - 2 : 2;
      const y = Math.max(lineHeight / 2, (height - (text.length - 1) * lineHeight) / 2);
      for (const [index, line] of text.entries()) context.fillText(line, x, y + index * lineHeight);
    }
    context.restore();
  }
  context.restore();
}
