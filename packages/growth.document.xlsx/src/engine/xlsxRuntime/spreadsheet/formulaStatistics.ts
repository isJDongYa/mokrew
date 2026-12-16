type NumericResult = number | '#DIV/0!' | '#NUM!' | '#N/A';
type Pair = readonly [number, number];

export const distributionStatistics = new Set(['AVEDEV', 'KURT', 'MODE', 'MODE.SNGL', 'SKEW', 'SKEW.P']);
export const regressionStatistics = new Set(['CORREL', 'COVAR', 'COVARIANCE.P', 'COVARIANCE.S', 'FORECAST',
  'FORECAST.LINEAR', 'INTERCEPT', 'PEARSON', 'RSQ', 'SLOPE', 'STEYX']);

function scaleOf(values: readonly number[]): number {
  return values.reduce((scale, value) => Math.max(scale, Math.abs(value)), 0) || 1;
}

// Work in units of the spread instead of the absolute offset. This keeps
// consecutive, large input values distinct even if their mean rounds to one
// of them, and avoids squaring an unscaled value for a standard deviation.
export function centeredSample(values: readonly number[]) {
  const first = values[0]!;
  const origin = values.every(x => Number.isFinite(x - first)) ? first : 0;
  const scale = values.reduce((m,x) => Math.max(m,Math.abs(x-origin)),0) || 1;
  const mean = values.reduce((s,x) => s+(x-origin)/scale,0)/values.length;
  const centered = (x:number) => (x-origin)/scale-mean;
  const squared = values.reduce((s,x) => s+centered(x)**2,0);
  return {scale,centered,squared};
}

export function varianceStatistic(values:readonly number[], population:boolean, deviation:boolean): NumericResult {
  const count = values.length - (population ? 0 : 1);
  if (count < 1) return '#DIV/0!';
  const {scale,squared} = centeredSample(values);
  const variance = squared/count;
  return deviation ? Math.sqrt(variance)*scale : variance*scale*scale;
}

export function trimmedMean(values: number[], percent: number): NumericResult {
  if (percent < 0 || percent >= 1) return '#NUM!';
  if (!values.length) return '#DIV/0!';
  const skip = Math.floor(values.length * percent / 2);
  values.sort((left, right) => left - right);
  const sample = values.slice(skip, values.length - skip);
  const scale = scaleOf(sample);
  return sample.reduce((sum, value) => sum + value / scale, 0) / sample.length * scale;
}

export function distributionStatistic(name: string, values: readonly number[]): NumericResult {
  const count = values.length;
  if (name === 'MODE' || name === 'MODE.SNGL') {
    const frequencies = new Map<number, number>();
    for (const value of values) frequencies.set(value, (frequencies.get(value) ?? 0) + 1);
    let most = 1;
    let mode: NumericResult = '#N/A';
    for (const [value, frequency] of frequencies) if (frequency > most) {
      most = frequency;
      mode = value;
    }
    return mode;
  }
  const minimum = name === 'KURT' ? 4 : name.startsWith('SKEW') ? 3 : 1;
  if (count < minimum) return '#DIV/0!';
  // Subtract a nearby origin *before* scaling. Dividing a tightly clustered
  // series by a large common offset first destroys its low-order differences.
  const origin=values.every(value=>Number.isFinite(value-values[0]!)) ? values[0]! : 0;
  const scale=values.reduce((m,value)=>Math.max(m,Math.abs(value-origin)),0)||1;
  const mean=values.reduce((sum,value)=>sum+(value-origin)/scale,0)/count;
  const delta=(value:number)=>(value-origin)/scale-mean;
  if (name === 'AVEDEV') return values.reduce((sum, value) => sum + Math.abs(delta(value)), 0) / count * scale;
  if (values.every(value => value === values[0])) return '#DIV/0!';
  const population = name === 'SKEW.P';
  const deviation = Math.sqrt(values.reduce((sum, value) => sum + delta(value) ** 2, 0) / (population ? count : count - 1));
  if (!deviation) return '#DIV/0!';
  if (name === 'KURT') {
    const fourth = values.reduce((sum, value) => sum + (delta(value) / deviation) ** 4, 0);
    return count * (count + 1) * fourth / ((count - 1) * (count - 2) * (count - 3))
      - 3 * (count - 1) ** 2 / ((count - 2) * (count - 3));
  }
  const third = values.reduce((sum, value) => sum + (delta(value) / deviation) ** 3, 0);
  return population ? third / count : count * third / ((count - 1) * (count - 2));
}

export function regressionStatistic(name: string, pairs: readonly Pair[], forecast?: number): NumericResult {
  if (!pairs.length) return name === 'PEARSON' || name.startsWith('FORECAST') ? '#N/A' : '#DIV/0!';
  if (name === 'COVAR' || name === 'COVARIANCE.P' || name === 'COVARIANCE.S') {
    const count = pairs.length - Number(name === 'COVARIANCE.S');
    if (!count) return '#DIV/0!';
    const a = centeredSample(pairs.map(pair=>pair[0]));
    const b = centeredSample(pairs.map(pair=>pair[1]));
    const covariance = pairs.reduce((sum,[y,x])=>sum+a.centered(y)*b.centered(x),0)/count;
    return covariance*Math.max(a.scale,b.scale)*Math.min(a.scale,b.scale);
  }
  let xScale = 0;
  let yScale = 0;
  for (const [y, x] of pairs) {
    xScale = Math.max(xScale, Math.abs(x));
    yScale = Math.max(yScale, Math.abs(y));
  }
  xScale ||= 1;
  yScale ||= 1;
  let count = 0;
  let meanX = 0;
  let meanY = 0;
  let varianceX = 0;
  let varianceY = 0;
  let covariance = 0;
  for (const [y, x] of pairs) {
    const dx = x / xScale - meanX;
    const dy = y / yScale - meanY;
    count++;
    meanX += dx / count;
    meanY += dy / count;
    varianceX += dx * (x / xScale - meanX);
    varianceY += dy * (y / yScale - meanY);
    covariance += dx * (y / yScale - meanY);
  }
  if (!varianceX) return '#DIV/0!';
  if (name === 'CORREL' || name === 'PEARSON' || name === 'RSQ') {
    if (!varianceY) return '#DIV/0!';
    const coefficient = Math.max(-1, Math.min(1, covariance / (Math.sqrt(varianceX) * Math.sqrt(varianceY))));
    return name === 'RSQ' ? coefficient * coefficient : coefficient;
  }
  const slope = covariance / varianceX;
  if (name === 'SLOPE') return slope * yScale / xScale;
  if (name === 'STEYX') {
    if (count < 3) return '#DIV/0!';
    const squared = pairs.reduce((sum, [y, x]) => sum + (y / yScale - meanY - slope * (x / xScale - meanX)) ** 2, 0);
    return Math.sqrt(squared / (count - 2)) * yScale;
  }
  const x = (forecast ?? 0) / xScale;
  return (meanY + slope * (x - meanX)) * yScale;
}
