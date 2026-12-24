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
export const data = (name, values, categories = ['A','B','C','D']) => ({ name, values, categories });
const two = [data('East', [2,-3,0,8]), data('West', [5,6,7,8])];
const positive = [data('North', [4,5,8,1]), data('South', [3,1,7,5])];
const date = ['2026-01-02','2026-01-05','2026-01-06','2026-01-09'];
const hlc = [data('High', [15,16,18,17], date), data('Low', [9,9,10,12], date), data('Close', [10,11,15,16], date)];
const sparse = [data('North', [2,null,0,8]), data('South', [3,4,5,6])];
const xy = [{ name: 'Pairs', xValues: [1,5,9,12], yValues: [3,2,7,8] }];
export const cases = [
  ['01', 'bar', two, { direction: 'col' }], ['01', 'bar', two, { direction: 'bar', grouping: 'stacked' }],
  ['02', 'line', sparse, { marker: 'diamond' }],
  ['03', 'pie', [positive[0]], { firstSliceAngle: 87, showLabels: true }],
  ['04', 'scatter', xy, { xAxis: { min: -2, max: 15 }, yAxis: { min: 0, max: 12 } }],
  ['05', 'area', two, { grouping: 'standard' }], ['05', 'area', two, { grouping: 'stacked' }],
  ['06', 'doughnut', positive, { holeSize: 43, firstSliceAngle: 15, showLabels: true }],
  ['07', 'radar', sparse, { radarStyle: 'filled' }], ['07', 'radar', positive, { radarStyle: 'marker' }],
  ['08', 'bubble', [{ ...xy[0], yValues: [3,null,7,8], bubbleSizes: [12,null,6,8] }], { bubbleScale: 135 }],
  ['09', 'surface', [...positive, data('Center', [7,6,8,4])], { bandColors: ['4279B5','7A6832','99FF66'] }],
  ['10', 'stock', hlc, {}], ['10', 'stock', [data('Open', [11,10,16,14], date), ...hlc], {}],
];
