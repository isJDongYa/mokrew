import type { CanvasEnvironment } from '@mokrew/contracts/environment';

type Canvas = InstanceType<Awaited<ReturnType<CanvasEnvironment['context']>>['Canvas']>;
type Point = [number, number];
type Label = { text: string; defaultAppearance: unknown; repeat: boolean; justify: unknown };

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
  if (color?.[2] === 'g' && channels.length === 1) rgb = Array(3).fill(channels[0]);
  if (color?.[2] === 'rg' && channels.length === 3) rgb = channels;
  if (color?.[2] === 'k' && channels.length === 4) rgb = channels.slice(0, 3).map(channel => 1 - Math.min(1, channel + channels[3]!));
  return { family, size, color: 'rgb(' + rgb.map(value => Math.round(value * 255)).join(', ') + ')' };
}

export function paintRedactionLabel(canvas: Canvas, page: { width: number; height: number },
  matrix: readonly number[], polygons: Point[][], label: Label): void {
  const [a, b, c, d, e, f] = matrix as [number, number, number, number, number, number];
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
