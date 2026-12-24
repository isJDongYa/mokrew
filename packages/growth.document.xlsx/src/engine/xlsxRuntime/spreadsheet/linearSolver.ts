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
const epsilon = 1e-8;

type Bound = { terms: number[]; maximum: number };
type Solution = { status: 'optimal'; values: number[]; score: number }
  | { status: 'infeasible' | 'unbounded' | 'limit' };

export type LinearProblem = { objective: number[]; bounds: Bound[]; nonnegative: boolean; integers: Set<number>; allDifferent: number[][] };

export function solveLinearProblem(problem: LinearProblem): Solution {
  const { objective, bounds, nonnegative, integers, allDifferent } = problem;
  const width = objective.length;
  const normalize = (terms: number[]) => nonnegative ? terms : [...terms, ...terms.map(value => -value)];
  const normalizedObjective = normalize(objective);
  const nodes = [bounds];
  let best: Extract<Solution, { status: 'optimal' }> | undefined;
  const budget = { work: 12_000_000 };
  for (let visited = 0; nodes.length && visited < 256 && budget.work > 0; visited++) {
    const branch = nodes.pop();
    if (!branch) break;
    const relaxation = simplex(normalizedObjective, branch.map(bound => ({ ...bound, terms: normalize(bound.terms) })), budget);
    if (relaxation.status === 'infeasible') continue;
    if (relaxation.status !== 'optimal') {
      // An unbounded integer relaxation need not contain any integer feasible point.
      return integers.size && relaxation.status === 'unbounded' ? { status: 'limit' } : relaxation;
    }
    if (best && relaxation.score <= best.score + epsilon) continue;
    const values = relaxation.values.slice(0, width).map((value, index) => nonnegative ? value : value - itemAt(relaxation.values, index + width));
    const fractional = Array.from(integers).find(index => Math.abs(itemAt(values, index) - Math.round(itemAt(values, index))) > epsilon);
    if (fractional === undefined) {
      const precise = values.map((value, index) => integers.has(index) ? Math.round(value) : Math.abs(value) < epsilon ? 0 : value);
      const collision = allDifferent.flatMap(group => {
        const seen = new Map<number,number>();
        for (const index of group) {
          const other = seen.get(itemAt(precise, index));
          if (other !== undefined) return [[other,index]];
          seen.set(itemAt(precise, index),index);
        }
        return [];
      })[0];
      if (collision) {
        const [left,right] = collision;
        const terms = objective.map((_,index) => index === left ? 1 : index === right ? -1 : 0);
        nodes.push([...branch,{terms,maximum:-1}]);
        nodes.push([...branch,{terms:terms.map(value=>-value),maximum:-1}]);
        continue;
      }
      best = { status: 'optimal', values: precise, score: relaxation.score };
      continue;
    }
    const terms = objective.map((_, index) => index === fractional ? 1 : 0);
    nodes.push([...branch, { terms: terms.map(value => -value), maximum: -Math.ceil(itemAt(values, fractional)) }]);
    nodes.push([...branch, { terms, maximum: Math.floor(itemAt(values, fractional)) }]);
  }
  if (nodes.length) return { status: 'limit' };
  return best ?? { status: 'infeasible' };
}

// Two-phase simplex for Ax ≤ b and x ≥ 0. Stable variable labels break lexicographic ties.
function simplex(objective: number[], bounds: Bound[], budget: { work: number }): Solution {
  const columns = objective.length;
  const rows = bounds.length;
  const scoreRow = rows;
  const phaseRow = rows + 1;
  const artificial = columns;
  const right = columns + 1;
  const basic = bounds.map((_, index) => columns + index);
  const nonbasic = [...objective.keys(), -1];
  const table = [...bounds.map(bound => [...bound.terms, -1, bound.maximum]),
    [...objective.map(value => -value), 0, 0], [...objective.map(() => 0), 1, 0]];
  const coefficient = (row: number, column: number): number => itemAt(itemAt(table, row), column);
  function pivot(row: number, column: number): boolean {
    budget.work -= table.length * (right + 1);
    if (budget.work < 0) return false;
    const pivotRow = itemAt(table, row);
    const inverse = 1 / itemAt(pivotRow, column);
    for (let i = 0; i < table.length; i++) {
      if (i === row) continue;
      const other = itemAt(table, i);
      const factor = itemAt(other, column) * inverse;
      for (let j = 0; j <= right; j++) {
        if (j !== column) other[j] = itemAt(other, j) - itemAt(pivotRow, j) * factor;
      }
      other[column] = -factor;
    }
    for (let j = 0; j <= right; j++) {
      if (j !== column) pivotRow[j] = itemAt(pivotRow, j) * inverse;
    }
    pivotRow[column] = inverse;
    [basic[row], nonbasic[column]] = [itemAt(nonbasic, column), itemAt(basic, row)];
    return true;
  }
  function run(phase: number): 'optimal' | 'unbounded' | 'limit' {
    for (;;) {
      let entering = -1;
      for (let column = 0; column <= artificial; column++) {
        if (phase === scoreRow && nonbasic[column] === -1 || coefficient(phase,column) >= -epsilon) continue;
        if (entering < 0 || itemAt(nonbasic, column) < itemAt(nonbasic, entering)) entering = column;
      }
      if (entering < 0) return 'optimal';
      let leaving = -1;
      let ratio = Infinity;
      for (let row = 0; row < rows; row++) {
        if (coefficient(row,entering) <= epsilon) continue;
        const next = coefficient(row,right) / coefficient(row,entering);
        if (next < ratio - epsilon || Math.abs(next - ratio) <= epsilon && (leaving < 0 || itemAt(basic, row) < itemAt(basic, leaving))) {
          leaving = row;
          ratio = next;
        }
      }
      if (leaving < 0) return 'unbounded';
      if (!pivot(leaving, entering)) return 'limit';
    }
  }
  let negativeRow = -1;
  for (let row = 0; row < rows; row++) {
    if (coefficient(row,right) < -epsilon && (negativeRow < 0 || coefficient(row,right) < coefficient(negativeRow,right))) negativeRow = row;
  }
  if (negativeRow >= 0) {
    if (!pivot(negativeRow, artificial)) return { status: 'limit' };
    const phase = run(phaseRow);
    if (phase === 'limit') return { status: phase };
    if (phase !== 'optimal' || Math.abs(coefficient(phaseRow,right)) > epsilon) return { status: 'infeasible' };
    const row = basic.indexOf(-1);
    if (row >= 0) {
      const choices = nonbasic.map((_, column) => column).filter(column => Math.abs(coefficient(row,column)) > epsilon);
      choices.sort((a, b) => itemAt(nonbasic, a) - itemAt(nonbasic, b));
      if (choices.length && !pivot(row, itemAt(choices, 0))) return { status: 'limit' };
    }
  }
  const status = run(scoreRow);
  if (status !== 'optimal') return { status };
  const values = objective.map(() => 0);
  for (let row = 0; row < rows; row++) {
    const key = itemAt(basic, row);
    if (key >= 0 && key < columns) values[key] = coefficient(row,right);
  }
  return { status, values, score: coefficient(scoreRow,right) };
}
