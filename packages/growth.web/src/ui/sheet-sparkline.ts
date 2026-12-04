import { element } from './dom.js';
import { numeric, object, stringValue } from './office-ribbon.js';

type Fields = Record<string, unknown>;
const number = (value: unknown): number | null => typeof value === 'number' && Number.isFinite(value) ? value : null;

function color(value: unknown, fallback: string) {
  const rgb = stringValue(object(value).rgb);
  return /^[\da-f]{6,8}$/iu.test(rgb) ? '#' + rgb.slice(-6) : fallback;
}

export function paintWorksheetSparkline(source: Fields, width: number, height: number): HTMLCanvasElement | undefined {
  if (!Array.isArray(source.values) || !source.values.length || width < 8 || height < 8) return;
  const group = object(source.group);
  const type = stringValue(group.type) || 'line';
  const date = Array.isArray(source.dates) ? source.dates.map(number) : [];
  const values = source.values.map(item => {
    const value = number(item);
    if (value === null) return group.displayEmptyCellsAs === 'zero' ? 0 : null;
    return type === 'stacked' ? Math.sign(value) : value;
  });
  const data = values.filter((item): item is number => item !== null);
  if (!data.length) return;
  const canvas = element('canvas', 'worksheet-sparkline');
  canvas.width = Math.max(1, Math.round(width - 6));
  canvas.height = Math.max(1, Math.round(height - 4));
  canvas.setAttribute('role', 'img');
  canvas.setAttribute('aria-label', stringValue(source.dataFormula) || stringValue(source.targetCell));
  canvas.dataset.sparklineType = type;
  const context = canvas.getContext('2d');
  if (!context) return canvas;
  const colors = object(group.colors), series = color(colors.series, '#4279b5');
  const lo = Math.min(...data), hi = Math.max(...data);
  const chosen = (type: unknown, individual: number, common: unknown, manual: unknown) => type === 'group' ? number(common) ?? individual
    : type === 'custom' ? number(manual) ?? individual : individual;
  const min = type === 'line' ? chosen(group.minAxisType, lo, source.groupMinimum, group.manualMin)
    : Math.min(0, chosen(group.minAxisType, lo, source.groupMinimum, group.manualMin));
  const max = type === 'line' ? chosen(group.maxAxisType, hi, source.groupMaximum, group.manualMax)
    : Math.max(0, chosen(group.maxAxisType, hi, source.groupMaximum, group.manualMax));
  const plot = { left: 3, right: canvas.width - 3, top: 2, bottom: canvas.height - 2 };
  const step = (plot.right - plot.left) / values.length;
  const history = date.filter((item): item is number => item !== null);
  const start = Math.min(...history), finish = Math.max(...history);
  const x = (index: number) => {
    const point = date[index];
    const relative = point !== null && point !== undefined && finish > start ? (point - start) / (finish - start)
      : type === 'line' ? index / Math.max(1, values.length - 1) : (index + .5) / values.length;
    return plot.left + (group.rightToLeft ? 1 - relative : relative) * (plot.right - plot.left);
  };
  const y = (value: number) => max > min ? plot.bottom - (value - min) / (max - min) * (plot.bottom - plot.top) : (plot.top + plot.bottom) / 2;
  const zero = y(Math.max(min, Math.min(max, 0)));
  if (group.displayXAxis && min <= 0 && max >= 0) {
    context.strokeStyle = color(colors.axis, '#9b9b9b');
    context.beginPath(); context.moveTo(plot.left, zero); context.lineTo(plot.right, zero); context.stroke();
  }
  if (type === 'line') {
    context.strokeStyle = series;
    context.lineWidth = (numeric(group.lineWeight) || .75) * 4 / 3;
    context.beginPath();
    let linked = false;
    for (const [index, value] of values.entries()) {
      if (value === null) { if (group.displayEmptyCellsAs !== 'span') linked = false; continue }
      if (linked) context.lineTo(x(index), y(value));
      else context.moveTo(x(index), y(value));
      linked = true;
    }
    context.stroke();
  }
  for (const [index, value] of values.entries()) {
    if (value === null) continue;
    const mark = group.high && value === hi ? 'high' : group.low && value === lo ? 'low' : group.first && index === 0 ? 'first'
      : group.last && index === values.length - 1 ? 'last' : group.negative && value < 0 ? 'negative' : group.markers ? 'markers' : undefined;
    context.fillStyle = mark ? color(colors[mark], mark === 'negative' ? '#b44c52' : series) : series;
    if (type === 'line') {
      if (!mark) continue;
      context.beginPath(); context.arc(x(index), y(value), 1.8, 0, Math.PI * 2); context.fill();
    } else {
      context.fillRect(x(index) - step * .31, Math.min(y(value), zero), step * .62, Math.max(1, Math.abs(y(value) - zero)));
    }
  }
  return canvas;
}
