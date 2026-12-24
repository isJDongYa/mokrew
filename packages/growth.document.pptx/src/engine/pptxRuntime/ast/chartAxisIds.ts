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
// The value space is xsd:unsignedInt. Keep the lexical ID for lossless replay,
// but compare numeric aliases (+1, 01, 1) when deciding whether an ID is free.
const integer = /^[+-]?\d+$/u;
const canonical = (id: string) => id.trim().replace(/^\+/u, '').replace(/^(-?)0+(?=\d)/u, '$1').replace(/^-0$/u, '0');
export function validChartAxisId(id: unknown): id is string {
  return typeof id === 'string' && integer.test(id.trim()) && Number(id) >= 0 && Number(id) <= 0xffffffff;
}

type Axis = Readonly<{id: string; crossAxisId?: string}>;
type Chart = Readonly<{axes?: readonly Axis[]; plotAxisIds?: readonly string[]; plots?: readonly {axisIds: readonly string[]}[]}>;

export function inspectChartAxisIds(chart: Chart) {
  const axes = chart.axes ?? [];
  const plots = chart.plots?.map(plot => plot.axisIds) ?? (chart.plotAxisIds ? [chart.plotAxisIds] : []);
  const definitions = new Set(axes.map(axis => canonical(axis.id)));
  const references = [...axes.map(axis => axis.crossAxisId), ...plots.flat()];
  const invalid = [...new Set([...axes.map(axis => axis.id), ...references].filter(
    (id): id is string => id !== undefined && !validChartAxisId(id)))];
  const dangling = references.filter(id => id === undefined || !definitions.has(canonical(id)));
  const ambiguous = axes.length !== definitions.size;
  // Do not guess how to repair duplicate definitions, absent references or
  // unsupported plot groups. Remapping in those cases can silently rebind data.
  const repairable = invalid.length > 0 && !ambiguous && !dangling.length && plots.some(ids => ids.length)
    && invalid.every(id => integer.test(id.trim()));
  return { invalid, dangling, ambiguous, repairable };
}

export function chartAxisIdRepair(chart: Chart) {
  const { invalid, repairable } = inspectChartAxisIds(chart);
  if (!invalid.length) return;
  if (!repairable || !chart.axes) throw new Error('PPTX chart axis references are missing or ambiguous');
  const occupied = new Set(chart.axes.map(axis => canonical(axis.id)));
  const replacements = new Map<string, string>();
  let next = 1;
  for (const id of invalid) {
    if (replacements.has(canonical(id))) continue;
    while (occupied.has(String(next))) next++;
    replacements.set(canonical(id), String(next++));
  }
  return Object.freeze(invalid.map(from => {
    const to = replacements.get(canonical(from));
    if (to === undefined) throw new Error('PPTX chart axis ID has no replacement');
    return Object.freeze({ from, to });
  }));
}
