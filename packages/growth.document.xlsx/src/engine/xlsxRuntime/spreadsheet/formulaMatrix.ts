import { NumericSum, sumNumbers } from '../ast/accumulator.js';

type Matrix = ReadonlyArray<ReadonlyArray<number>>;
type MatrixError = '#NUM!' | '#VALUE!' | '#N/A' | '#DIV/0!';
type MatrixValue = number | MatrixError;
const dot = (a: readonly number[], b: readonly number[]) => a.reduce((sum, value, index) => sum + value * b[index]!, 0);
const transpose = (rows: Matrix): number[][] => rows[0]!.map((_, column) => rows.map(row => row[column]!));
const maxDenseOperations = 32_000_000;

export function multiplyMatrices(left: Matrix, right: Matrix): number[][] | MatrixError {
  if (left[0]!.length !== right.length) return '#VALUE!';
  const width = right[0]!.length;
  if (left.length * right.length * width > maxDenseOperations) return '#NUM!';
  const columns = transpose(right);
  const result = left.map(row => columns.map(column => {
    const sum = new NumericSum();
    for (let i = 0; i < row.length; i++) sum.add(row[i]! * column[i]!);
    return sum.total();
  }));
  return result.every(row => row.every(Number.isFinite)) ? result : '#NUM!';
}

// Fraction-free elimination gives an exact singularity test for small
// integral matrices. Ordinary elimination can manufacture a tiny nonzero
// final pivot, and a huge, spurious inverse for a dependent row.
function integerDeterminant(source: Matrix) {
  const data = source.map(row => row.map(BigInt));
  const size = data.length;
  let divisor = 1n, sign = 1n;
  for (let col = 0; col < size - 1; col++) {
    if (!data[col]![col]) {
      const next = data.findIndex((row,i) => i > col && row[col] !== 0n);
      if (next < 0) return 0n;
      [data[col],data[next]] = [data[next]!,data[col]!];
      sign = -sign;
    }
    const row = data[col]!, pivot = row[col]!;
    for (let i = col + 1; i < size; i++) {
      const target = data[i]!;
      for (let j = col + 1; j < size; j++) {
        target[j] = (target[j]! * pivot - target[col]! * row[j]!) / divisor;
      }
    }
    divisor = pivot;
  }
  return sign * data[size-1]![size-1]!;
}

export function solveSquareMatrix(source: Matrix, invert: boolean): number | number[][] | MatrixError {
  const size = source.length;
  if (source[0]!.length !== size) return '#VALUE!';
  if (size ** 3 > maxDenseOperations) return '#NUM!';
  if (size <= 16 && source.every(row => row.every(Number.isSafeInteger))) {
    const exact = integerDeterminant(source);
    if (!invert) return Number(exact);
    if (!exact) return '#NUM!';
  }
  const rowWidth = invert ? size * 2 : size;
  const data = source.map((row, index) => invert
    ? [...row, ...Array.from({ length: size }, (_, column) => Number(index === column))]
    : [...row]);
  let determinant = 1, exponent = 0;
  for (let index = 0; index < size; index++) {
    let pivot = index;
    for (let row = index + 1; row < size; row++) {
      if (Math.abs(data[row]![index]!) > Math.abs(data[pivot]![index]!)) pivot = row;
    }
    if (pivot !== index) {
      [data[index], data[pivot]] = [data[pivot]!, data[index]!];
      determinant = -determinant;
    }
    const row = data[index]!;
    const value = row[index]!;
    if (!Number.isFinite(value)) return '#NUM!';
    if (!value) return invert ? '#NUM!' : 0;
    if (!invert) {
      // Keep the product in range even if very large pivots precede
      // reciprocal ones. Apply the combined scale only at the end.
      const power = Math.min(1023, Math.floor(Math.log2(Math.abs(value))));
      determinant *= value / 2 ** power;
      exponent += power;
      if (Math.abs(determinant) >= 2) { determinant /= 2; exponent++; }
    }
    if (invert) for (let column = index; column < rowWidth; column++) row[column] = row[column]! / value;
    for (let index2 = invert ? 0 : index + 1; index2 < size; index2++) {
      if (index2 === index) continue;
      const other = data[index2]!;
      const scale = invert ? other[index]! : other[index]! / value;
      other[index] = 0;
      for (let column = index + 1; column < rowWidth; column++) other[column] = other[column]! - scale * row[column]!;
    }
  }
  if (invert) {
    const inverse = data.map(row => row.slice(size).map(value => value === 0 ? 0 : value));
    return inverse.every(row => row.every(Number.isFinite)) ? inverse : '#NUM!';
  }
  determinant *= 2 ** exponent;
  return Number.isFinite(determinant) ? determinant || 0 : '#NUM!';
}

export function frequencyDistribution(data: readonly number[], bins: readonly number[]): number[][] {
  const order = bins.map((value, index) => ({ value, index })).sort((a, b) => a.value - b.value);
  const counts = Array.from({ length: bins.length + 1 }, () => [0]);
  for (const value of data) {
    let left = 0;
    let right = order.length;
    while (left < right) {
      const center = (left + right) >>> 1;
      if (order[center]!.value < value) left = center + 1;
      else right = center;
    }
    const index = order[left]?.index ?? bins.length;
    counts[index]![0] = counts[index]![0]! + 1;
  }
  return counts;
}

export function probabilityBetween(values: readonly number[], probabilities: readonly number[], lower: number, upper: number): MatrixValue {
  if (values.length !== probabilities.length || !values.length) return '#N/A';
  if (probabilities.some(value => value <= 0 || value > 1)) return '#NUM!';
  const total = probabilities.reduce((sum, value) => sum + value, 0);
  if (Math.abs(total - 1) > 1e-12) return '#NUM!';
  return probabilities.reduce((sum, value, index) => values[index]! >= lower && values[index]! <= upper ? sum + value : sum, 0);
}

/** Orthogonal columns avoid squaring the condition number as normal equations do. */
function fitRegression(predictors: Matrix, observed: readonly number[], constant: boolean) {
  const count = observed.length;
  if (count * (predictors[0]!.length + Number(constant)) ** 2 > maxDenseOperations) return;
  // Translate before forming the QR basis. With an intercept this preserves
  // the model, but prevents a narrow column at a large offset being dropped
  // as collinear with the constant. No translation is valid through zero.
  const offset = (v:readonly number[]) => constant && v.every(x => Number.isFinite(x-v[0]!)) ? v[0]! : 0;
  const columns = transpose(predictors);
  const origins = columns.map(offset);
  const shifts = columns.map((column,j) => column.map(x => x - origins[j]!));
  const scales = shifts.map(column => column.reduce((m,v) => Math.max(m,Math.abs(v)),0) || 1);
  const normalized = shifts.map((column,j) => column.map(v => v / scales[j]!));
  const y0 = offset(observed);
  const target = observed.map(y => y-y0);
  const columnsWithConstant = constant ? [observed.map(() => 1), ...normalized] : normalized;
  const retained: number[] = [];
  const basis: number[][] = [];
  const triangular: number[][] = [];
  for (const [index, column] of columnsWithConstant.entries()) {
    const residual = [...column];
    const projections = basis.map(() => 0);
    for (let pass = 0; pass < 2; pass++) {
      for (const [axis, normalized] of basis.entries()) {
        const scale = dot(normalized, residual);
        projections[axis] = projections[axis]! + scale;
        for (let item = 0; item < count; item++) residual[item] = residual[item]! - scale * normalized[item]!;
      }
    }
    const norm = Math.sqrt(dot(residual, residual));
    if (!Number.isFinite(norm)) return;
    if (norm <= Math.sqrt(dot(column, column)) * Number.EPSILON * Math.max(1, count) * 8) continue;
    for (const [axis, projection] of projections.entries()) triangular[axis]!.push(projection);
    triangular.push([...basis.map(() => 0), norm]);
    basis.push(residual.map(value => value / norm));
    retained.push(index);
  }
  if (!basis.length) return;
  const coefficients = columnsWithConstant.map(() => 0);
  const solve = (target: number[]) => {
    for (let row = target.length - 1; row >= 0; row--) {
      for (let column = row + 1; column < target.length; column++) {
        target[row] = target[row]! - triangular[row]![column]! * target[column]!;
      }
      target[row] = target[row]! / triangular[row]![row]!;
    }
    return target;
  };
  solve(basis.map(axis => dot(axis, target))).forEach((value, index) => { coefficients[retained[index]!] = value; });
  if (!coefficients.every(Number.isFinite)) return;
  const localConstant = constant ? coefficients[0]! : 0;
  const slopes = coefficients.slice(Number(constant)).map((v,j) => v / scales[j]!);
  const intercept = sumNumbers([y0, localConstant, ...slopes.map((s,j) => -s*origins[j]!)]);
  const fitted = (row:readonly number[]) => sumNumbers([localConstant, ...row.map((x,j) => (x-origins[j]!)*slopes[j]!)]);
  const predict = (row:readonly number[]) => y0 + fitted(row);
  const residualSS = target.reduce((sum, truth, index) => sum + (truth - fitted(predictors[index]!)) ** 2, 0);
  const mean = constant ? sumNumbers(target) / count : 0;
  const totalSS = target.reduce((sum, truth) => sum + (truth - mean) ** 2, 0);
  const df = count - retained.length;
  const regressionDF = retained.length - Number(constant);
  const standardVariance = df ? residualSS / df : NaN;
  const errors = () => {
    const variances = coefficients.map(() => 0);
    for (const col of retained.keys()) {
      const inverse = solve(retained.map((_, index) => Number(col === index)));
      // The inverse triangular factors describe the translated model.
      // Apply the same change of basis to each column before taking norms.
      let interceptFactor = 0;
      inverse.forEach((value, index) => {
        const key = retained[index]!;
        if (constant && key === 0) { interceptFactor = value; return; }
        const axis = key - Number(constant);
        const unscaled = value / scales[axis]!;
        variances[key] = variances[key]! + unscaled ** 2;
        interceptFactor -= origins[axis]! * unscaled;
      });
      if (constant) variances[0] = variances[0]! + interceptFactor ** 2;
    }
    return variances.map(value => Math.sqrt(value * standardVariance));
  };
  return { intercept, slopes, predict, residualSS, totalSS, df, regressionDF, errors, standardVariance };
}

type RegressionInput = { knownY: Matrix; knownX?: Matrix; newX?: Matrix; constant: boolean; statistics: boolean };
export function regressionArray(name: string, input: RegressionInput): MatrixValue[][] | MatrixError {
  const { knownY, knownX, newX, constant, statistics } = input;
  const exponential = name === 'GROWTH' || name === 'LOGEST';
  const predict = name === 'TREND' || name === 'GROWTH';
  const observed = knownY.flat();
  if (exponential && observed.some(value => value <= 0)) return '#NUM!';
  const horizontal = knownY.length === 1;
  const equal = knownX && knownY.length === knownX.length && knownY[0]!.length === knownX[0]!.length;
  const independent = !knownX ? observed.map((_, index) => [index + 1]) : equal ? knownX.flat().map(value => [value])
    : horizontal ? transpose(knownX) : knownY[0]!.length === 1 ? knownX : undefined;
  if (independent?.length !== observed.length) return '#VALUE!';
  const model = fitRegression(independent, exponential ? observed.map(Math.log) : observed, constant);
  if (!model) return '#NUM!';
  const transform = (value: number): number => exponential ? Math.exp(value) : value;
  if (predict) {
    const size = independent[0]!.length;
    const inputs = !newX ? independent : size === 1 ? newX.flat().map(value => [value])
      : horizontal ? transpose(newX) : newX;
    if (!inputs.every(row => row.length === size)) return '#VALUE!';
    const values = inputs.map(row => transform(model.predict(row)));
    if (values.some(value => !Number.isFinite(value))) return '#NUM!';
    if (size > 1) return horizontal ? [values] : values.map(value => [value]);
    const shape = newX ?? knownY;
    let index = 0;
    return shape.map(row => row.map(() => values[index++]!));
  }
  const coefficients = [...model.slopes].reverse().map(transform);
  coefficients.push(transform(model.intercept));
  if (!coefficients.every(Number.isFinite)) return '#NUM!';
  if (!statistics) return [coefficients];
  const standardErrors = model.errors();
  const slopeErrors = (constant ? standardErrors.slice(1) : standardErrors).reverse();
  const diagnostic = (value: number): MatrixValue => Number.isFinite(value) ? value : '#DIV/0!';
  const ssreg = Math.max(0, model.totalSS - model.residualSS);
  const padded = (...items: MatrixValue[]) => [...items, ...coefficients.slice(items.length).map(() => '#N/A' as MatrixValue)];
  return [
    coefficients,
    [...slopeErrors.map(diagnostic), constant ? diagnostic(standardErrors[0]!) : '#N/A'],
    padded(diagnostic(ssreg / model.totalSS), diagnostic(Math.sqrt(model.standardVariance))),
    padded(diagnostic(ssreg / model.regressionDF / model.standardVariance), model.df),
    padded(ssreg, model.residualSS),
  ];
}
